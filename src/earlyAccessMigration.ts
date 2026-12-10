import Database from "@tauri-apps/plugin-sql";
import { invoke } from "@tauri-apps/api/core";
import { createTrackerBackup } from "./trackerSnapshot";
import { join } from "@tauri-apps/api/path";
import { isCanonicalCatalogueReady } from "./catalogueSync";

const STANDARD_PROFILE_ID = "standard";
const EARLY_ACCESS_STANDARD_ID = "early-access-standard";

const MIGRATION_KEY = "early_access_migration_v1";

type SqliteTransactionStatement = {
  sql: string;
  params?: string[];
};

export async function prepareFullReleaseInstall(
  db: Database,
) {
  const existingCollection = await db.select<
    { has_existing_collection: number }[]
  >(`
    SELECT (
      EXISTS (
        SELECT 1
        FROM app_meta
        WHERE key = 'collection_profiles_migrated_v1'
      )
      OR EXISTS (
        SELECT 1 FROM unique_tracking
      )
      OR EXISTS (
        SELECT 1 FROM imported_collection
      )
      OR EXISTS (
        SELECT 1
        FROM sqlite_master
        WHERE type = 'table'
          AND name = 'collection_profiles'
      )
    ) AS has_existing_collection
  `);

  if (
    Number(existingCollection[0]?.has_existing_collection) === 0
  ) {
    await db.execute(
      `
        INSERT OR IGNORE INTO app_meta (key, value)
        VALUES (?, 'fresh-install')
      `,
      [MIGRATION_KEY],
    );
  }
}

export async function migrateEarlyAccessCollections(
  db: Database,
  backupDirectory: string,
) {
  // Check whether the migration has already happened.
  const migrationState = await db.select<
    { value: string }[]
  >(
    `
      SELECT value
      FROM app_meta
      WHERE key = ?
    `,
    [MIGRATION_KEY],
  );

  if (migrationState.length > 0) {
    return null;
  }

  // Never migrate without creating a backup first.
  if (!backupDirectory) {
    throw new Error(
      "A backup folder is required before migrating Early Access collections.",
    );
  }

  // Preserve the complete database before migrating.
const databaseBackupPath = await join(
  backupDirectory,
  `poe2-pre-1.0-${Date.now()}.db`,
);

await db.execute(
  "VACUUM INTO ?",
  [databaseBackupPath],
);

  const backup = await createTrackerBackup(
    db,
    backupDirectory,
  );

  const canonicalReady =
  await isCanonicalCatalogueReady(db);

  const existingImportTables = await db.select<
  { name: string }[]
>(`
  SELECT name
  FROM sqlite_master
  WHERE type = 'table'
    AND name IN (
      'import_reconciliation',
      'import_manual_resolutions'
    )
`);

  const statements: SqliteTransactionStatement[] = [
    // Prevent the migration from running twice.
    {
      sql: `
        INSERT INTO app_meta (key, value)
        VALUES (?, 'yes')
      `,
      params: [MIGRATION_KEY],
    },

    // Preserve the Early Access catalogue.
{
  sql: `
    CREATE TABLE early_access_unique_variants AS
    SELECT v.*
    FROM unique_variants v
    WHERE
      ${
        canonicalReady
          ? "v.source IN ('poewiki', 'built-in-special')"
          : "1 = 1"
      }
      AND NOT (
        v.source = 'poewiki'
        AND EXISTS (
          SELECT 1
          FROM unique_variants special
          WHERE
            special.family_id = v.family_id
            AND special.source = 'built-in-special'
        )
      )
  `,
},

// Ensure catalogue IDs remain unique.
{
  sql: `
    CREATE UNIQUE INDEX early_access_variant_id
    ON early_access_unique_variants (id)
  `,
},

// Preserve special edition availability.
{
  sql: `
    CREATE TABLE early_access_unique_variant_editions AS
    SELECT editions.*
    FROM unique_variant_editions editions
    WHERE editions.variant_id IN (
      SELECT id
      FROM early_access_unique_variants
    )
  `,
},

{
  sql: `
    CREATE UNIQUE INDEX early_access_edition_id
    ON early_access_unique_variant_editions (
      variant_id,
      edition
    )
  `,
},

    // Create the separate, playable Early Access Standard collection.
// The archived flag excludes it from normal league rollovers
// and bulk operations targeting full-release collections.
// Manual tracking remains available.
    {
      sql: `
        INSERT INTO collection_profiles (
          id,
          name,
          kind,
          league_key,
          is_archived,
          sort_order,
          created_at
        )
        SELECT
          ?,
          'Early Access Standard',
          'early-access',
          NULL,
          1,
          100,
          created_at
        FROM collection_profiles
        WHERE id = ?
      `,
      params: [
        EARLY_ACCESS_STANDARD_ID,
        STANDARD_PROFILE_ID,
      ],
    },

    // Move existing Standard ownership flags.
    {
      sql: `
        UPDATE profile_unique_tracking
        SET profile_id = ?
        WHERE profile_id = ?
      `,
      params: [
        EARLY_ACCESS_STANDARD_ID,
        STANDARD_PROFILE_ID,
      ],
    },

    // Move existing Standard review statuses.
    {
      sql: `
        UPDATE profile_collection_review
        SET profile_id = ?
        WHERE profile_id = ?
      `,
      params: [
        EARLY_ACCESS_STANDARD_ID,
        STANDARD_PROFILE_ID,
      ],
    },

    // Ensure the manual import review table exists.
    {
      sql: `
        CREATE TABLE IF NOT EXISTS import_review_progress (
          profile_id TEXT NOT NULL,
          import_id TEXT NOT NULL,
          decision TEXT NOT NULL,
          confirmed_at INTEGER NOT NULL,
          PRIMARY KEY (profile_id, import_id)
        )
      `,
    },

    // Preserve Standard's manual import review history.
    {
      sql: `
        UPDATE import_review_progress
        SET profile_id = ?
        WHERE profile_id = ?
      `,
      params: [
        EARLY_ACCESS_STANDARD_ID,
        STANDARD_PROFILE_ID,
      ],
    },

    // Merge ownership from leagues that have not
// already rolled over into Early Access Standard.
{
  sql: `
    INSERT OR IGNORE INTO profile_unique_tracking (
      profile_id,
      unique_id,
      flag
    )
    SELECT
      ?,
      tracking.unique_id,
      tracking.flag
    FROM profile_unique_tracking tracking
    JOIN collection_profiles profiles
      ON profiles.id = tracking.profile_id
    WHERE profiles.kind = 'challenge'
      AND profiles.is_archived = 0
  `,
  params: [EARLY_ACCESS_STANDARD_ID],
},

// Mark all collected Early Access Standard uniques
// as reviewed after merging ownership.
{
  sql: `
    INSERT OR REPLACE INTO profile_collection_review (
      profile_id,
      unique_id,
      reviewed
    )
    SELECT
      ?,
      unique_id,
      1
    FROM profile_unique_tracking
    WHERE profile_id = ?
    GROUP BY unique_id
  `,
  params: [
    EARLY_ACCESS_STANDARD_ID,
    EARLY_ACCESS_STANDARD_ID,
  ],
},

    // Preserve all previous Early Access league profiles.
    {
      sql: `
        UPDATE collection_profiles
        SET
          kind = 'early-access',
          is_archived = 1,
          sort_order = 110
        WHERE kind = 'challenge'
      `,
    },

    // Redirect historical rollover records.
    {
      sql: `
        UPDATE league_rollovers
        SET
          new_league_key = ?,
          new_league_name = 'Early Access Standard'
        WHERE new_league_key = ?
      `,
      params: [
        EARLY_ACCESS_STANDARD_ID,
        STANDARD_PROFILE_ID,
      ],
    },

    // Make the original Standard profile a fresh collection.
    {
      sql: `
        UPDATE collection_profiles
        SET
          name = 'Standard',
          kind = 'standard',
          is_archived = 0,
          sort_order = 0,
          created_at = CURRENT_TIMESTAMP
        WHERE id = ?
      `,
      params: [STANDARD_PROFILE_ID],
    },

    // Mark existing catalogue entries as Missing in Standard.
    {
      sql: `
        INSERT OR IGNORE INTO profile_collection_review (
          profile_id,
          unique_id,
          reviewed
        )
        SELECT ?, id, 1
        FROM unique_variants
        WHERE source IN (
          'poewiki',
          'built-in-special'
        )
      `,
      params: [STANDARD_PROFILE_ID],
    },

    // Clear obsolete spreadsheet reference data.
// Actual profile ownership has already been preserved.
{
  sql: "DELETE FROM imported_collection",
},
{
  sql: "DELETE FROM unique_tracking",
},
{
  sql: "DELETE FROM collection_review",
},
{
  sql: "DELETE FROM import_review_progress",
},

...existingImportTables.map((table) => ({
  sql: `DELETE FROM ${table.name}`,
})),

    // Remove outdated notifications, import metadata,
// and the previous catalogue update timestamp.
{
  sql: `
    DELETE FROM app_meta
    WHERE key IN (
      'pending_new_league_detections_v1',
      'pending_tracker_discovery_notices_v1',
      'source_file',
      'source_import_mode',
      'last_catalogue_check_at'
    )
  `,
},

    // Select the fresh Standard collection.
    {
      sql: `
        INSERT OR REPLACE INTO app_meta (key, value)
        VALUES ('active_collection_profile', ?)
      `,
      params: [STANDARD_PROFILE_ID],
    },
  ];

  // Execute everything as one database transaction.
  await invoke("execute_sqlite_transaction", {
    statements,
    commit: true,
  });

  return backup.path;
}