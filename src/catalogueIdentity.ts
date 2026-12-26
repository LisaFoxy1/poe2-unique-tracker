import Database from "@tauri-apps/plugin-sql";
import { invoke } from "@tauri-apps/api/core";

type IdentityItem = {
  id: string;
  name: string;
  base_type: string | null;
  item_type: string;
};

function slug(value: string): string {
  return value
    .normalize("NFKD")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "");
}

export async function recoverWikiIdentityChanges(
  db: Database,
  before: IdentityItem[],
  after: IdentityItem[]
): Promise<string[]> {
  const savedIds = await db.select<
    { unique_id: string }[]
  >(`
    SELECT t.unique_id
    FROM profile_unique_tracking t
    JOIN collection_profiles p ON p.id = t.profile_id
    WHERE p.kind IN ('standard', 'challenge')

    UNION

    SELECT r.unique_id
    FROM profile_collection_review r
    JOIN collection_profiles p ON p.id = r.profile_id
    WHERE p.kind IN ('standard', 'challenge')
  `);

  const knownIds = new Set([
    ...before.map((item) => item.id),
    ...savedIds.map((row) => row.unique_id),
  ]);

  const currentIds = new Set(
    after.map((item) => item.id)
  );

  const replacements: {
    oldId: string;
    newId: string;
  }[] = [];

  for (const item of after) {
    const match = /^poewiki:(\d+):/.exec(item.id);

    if (!match || !item.base_type) {
      continue;
    }

    const prefix = `poewiki:${match[1]}:`;
    const baseSlug = slug(item.base_type);

    if (!baseSlug) {
      continue;
    }

    const fallbackId = `${prefix}${baseSlug}`;

    const currentPageItems = after.filter(
      (entry) => entry.id.startsWith(prefix)
    );

    const previousPageItems = before.filter(
      (entry) => entry.id.startsWith(prefix)
    );

    // Never guess between multiple variants.
    if (
      currentPageItems.length !== 1 ||
      previousPageItems.length > 1
    ) {
      continue;
    }

    const previous = previousPageItems[0];

    let oldId: string | null = null;

    // The Wiki now provides an internal base item ID.
    if (
      item.id.startsWith(`${prefix}metadata-`) &&
      knownIds.has(fallbackId) &&
      !currentIds.has(fallbackId)
    ) {
      if (
        previous &&
        previous.id !== fallbackId &&
        previous.id !== item.id
      ) {
        continue;
      }

      oldId = fallbackId;
    }

    // The Wiki has temporarily stopped providing
    // an internal base item ID.
    else if (
      item.id === fallbackId &&
      previous?.id.startsWith(`${prefix}metadata-`)
    ) {
      oldId = previous.id;
    }

    if (!oldId || currentIds.has(oldId)) {
      continue;
    }

    // If the previous catalogue entry still exists,
    // verify its identity before transferring anything.
    if (
      previous?.id === oldId &&
      (
        slug(previous.name) !== slug(item.name) ||
        slug(previous.base_type ?? "") !== baseSlug ||
        previous.item_type !== item.item_type
      )
    ) {
      continue;
    }

    replacements.push({
      oldId,
      newId: item.id,
    });
  }

  if (replacements.length === 0) {
    return [];
  }

  const statements: {
    sql: string;
    params: string[];
  }[] = [];

  for (const { oldId, newId } of replacements) {
    statements.push(
      {
        sql: `
          INSERT OR IGNORE INTO profile_unique_tracking (
            profile_id, unique_id, flag
          )
          SELECT t.profile_id, ?, t.flag
          FROM profile_unique_tracking t
          JOIN collection_profiles p
            ON p.id = t.profile_id
          WHERE t.unique_id = ?
            AND p.kind IN ('standard', 'challenge')
        `,
        params: [newId, oldId],
      },
      {
        sql: `
          INSERT INTO profile_collection_review (
            profile_id, unique_id, reviewed
          )
          SELECT r.profile_id, ?, r.reviewed
          FROM profile_collection_review r
          JOIN collection_profiles p
            ON p.id = r.profile_id
          WHERE r.unique_id = ?
            AND p.kind IN ('standard', 'challenge')
          ON CONFLICT(profile_id, unique_id)
          DO UPDATE SET reviewed = MAX(
            profile_collection_review.reviewed,
            excluded.reviewed
          )
        `,
        params: [newId, oldId],
      },
      {
        sql: `
          DELETE FROM profile_unique_tracking
          WHERE unique_id = ?
            AND profile_id IN (
              SELECT id FROM collection_profiles
              WHERE kind IN ('standard', 'challenge')
            )
        `,
        params: [oldId],
      },
      {
        sql: `
          DELETE FROM profile_collection_review
          WHERE unique_id = ?
            AND profile_id IN (
              SELECT id FROM collection_profiles
              WHERE kind IN ('standard', 'challenge')
            )
        `,
        params: [oldId],
      }
    );
  }

  await invoke("execute_sqlite_transaction", {
    statements,
    commit: true,
  });

  console.table(replacements);

  return replacements.map(
    (replacement) => replacement.newId
  );
}