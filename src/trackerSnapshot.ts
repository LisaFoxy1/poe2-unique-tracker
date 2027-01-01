import { getVersion } from "@tauri-apps/api/app";
import { invoke } from "@tauri-apps/api/core";
import { open, save } from "@tauri-apps/plugin-dialog";
import { writeFile } from "@tauri-apps/plugin-fs";
import Database from "@tauri-apps/plugin-sql";
import { utils, write, type WorkBook } from "xlsx";
import {
  readValidatedWorkbook,
  validateWorkbookBounds,
  validateWorkbookSize,
} from "./workbookValidation";
import { isCanonicalCatalogueReady } from "./catalogueSync";
import { FULL_RELEASE_CUTOFF } from "./releaseTransition";

const SNAPSHOT_FORMAT = "PoE 2 Unique Tracker Snapshot";
const SNAPSHOT_VERSION = 2;

type SnapshotEra = "early-access" | "full-release";
type DetectedSnapshotEra = SnapshotEra | "unknown";
type SnapshotRestoreMode =
  | "all"
  | "early-access-only"
  | "unknown";

const EARLY_ACCESS_STANDARD_ID =
  "early-access-standard";

const STANDARD_PROFILE_ID = "standard";

const TRACKING_FLAGS = [
  "owned",
  "wearing",
  "foil",
  "foulborn",
  "vestigial",
] as const;

type TrackingFlag = (typeof TRACKING_FLAGS)[number];

type SqliteTransactionStatement = {
  sql: string;
  params?: string[];
};

type SnapshotCatalogueItem = {
  id: string;
  family_id: string;
  name: string;
  base_type: string | null;
  item_type: string;
  variant_label: string | null;
  release_version: string | null;
  drop_enabled: number;
  drop_restricted: number;
  is_replica: number;
  has_legacy_variants: number;
  is_legacy_only: number;
  removal_version: string | null;
  source: string;
};

type SnapshotEdition = {
  variant_id: string;
  edition: string;
  availability: string;
  source: string;
  checked_at: number;
};

type SnapshotProfile = {
  id: string;
  name: string;
  kind: "standard" | "challenge" | "early-access";
  leagueKey: string;
  isArchived: boolean;
  sortOrder: number;
  createdAt: string;
};

type SnapshotCollectionRow = {
  profileId: string;
  uniqueId: string;
  name: string;
  baseType: string;
  itemType: string;
  variant: string;
  reviewed: boolean;
  flags: TrackingFlag[];
};

type ParsedSnapshot = {
  version: number;
  era: DetectedSnapshotEra;
  earlyAccessCatalogue: SnapshotCatalogueItem[];
  earlyAccessEditions: SnapshotEdition[];
  fileName: string;
  path: string;
  fileHash: string;
  exportedAt: string;
  activeProfileId: string;
  profiles: SnapshotProfile[];
  collection: SnapshotCollectionRow[];
};

export type TrackerSnapshotPreview = {
  restoreMode: SnapshotRestoreMode;
  version: number;
  era: DetectedSnapshotEra;
  confirmedEra: SnapshotEra | null;
  targetEra: SnapshotEra;
  fileName: string;
  path: string;
  fileHash: string;
  exportedAt: string;
  activeProfileId: string;
  profiles: Array<{
    id: string;
    name: string;
    kind: "standard" | "challenge" | "early-access";
    isArchived: boolean;
  }>;
  collectionRows: number;
};

export type TrackerSnapshotExportSummary = {
  fileName: string;
  path: string;
  profileCount: number;
  collectionRows: number;
};

export type TrackerSnapshotRestoreSummary = {
  fileName: string;
  profileCount: number;
  collectionRows: number;
  restoredTrackingFlags: number;
  remappedUniqueIds: number;
  skippedUnknownUniques: number;
  activeProfileId: string;
};

async function getCollectionEra(
  db: Database,
): Promise<SnapshotEra> {
  const migrationState = await db.select<
    { value: string }[]
  >(`
    SELECT value
    FROM app_meta
    WHERE key = 'early_access_migration_v1'
  `);

  return migrationState.length > 0
    ? "full-release"
    : "early-access";
}

function getSnapshotRestoreMode(
  sourceEra: DetectedSnapshotEra,
  targetEra: SnapshotEra,
): SnapshotRestoreMode {
  if (sourceEra === "unknown") {
    return "unknown";
  }

  if (
    sourceEra === "full-release" &&
    targetEra === "early-access"
  ) {
    throw new Error(
      "A full-release snapshot cannot be restored before the Early Access transition.",
    );
  }

  return sourceEra === "early-access" &&
    targetEra === "full-release"
    ? "early-access-only"
    : "all";
}

function convertEarlyAccessSnapshot(
  snapshot: ParsedSnapshot,
): ParsedSnapshot {
  const profileIds = new Map<string, string>();

  const endingLeagueIds = new Set(
    snapshot.profiles
      .filter(
        (profile) =>
          profile.kind === "challenge" &&
          !profile.isArchived,
      )
      .map((profile) => profile.id),
  );

  const profiles: SnapshotProfile[] =
    snapshot.profiles.map((profile) => {
      const isStandard =
        profile.id === STANDARD_PROFILE_ID;

      const id = isStandard
        ? EARLY_ACCESS_STANDARD_ID
        : `early-access:${profile.id}`;

      profileIds.set(profile.id, id);

      return {
        ...profile,
        id,
        name: isStandard
          ? "Early Access Standard"
          : profile.name,
        kind: "early-access",
        isArchived: true,
        sortOrder: isStandard ? 100 : 110,
      };
    });

  const collection = snapshot.collection.map(
    (row) => ({
      ...row,
      profileId: profileIds.get(row.profileId)!,
      flags: [...row.flags],
    }),
  );

  const standardRows = new Map(
    collection
      .filter(
        (row) =>
          row.profileId === EARLY_ACCESS_STANDARD_ID,
      )
      .map((row) => [row.uniqueId, row]),
  );

  // Merge ownership from leagues that had not ended
  // when this snapshot was exported.
  for (const row of snapshot.collection) {
    if (
      !endingLeagueIds.has(row.profileId) ||
      row.flags.length === 0
    ) {
      continue;
    }

    const existing = standardRows.get(row.uniqueId);

    if (existing) {
      existing.flags = Array.from(
        new Set([...existing.flags, ...row.flags]),
      );

      existing.reviewed = true;
    } else {
      const mergedRow = {
        ...row,
        profileId: EARLY_ACCESS_STANDARD_ID,
        flags: [...row.flags],
        reviewed: true,
      };

      collection.push(mergedRow);
      standardRows.set(row.uniqueId, mergedRow);
    }
  }

  return {
    ...snapshot,
    profiles,
    collection,
    activeProfileId: STANDARD_PROFILE_ID,
  };
}

function fileNameFromPath(path: string) {
  return path.split(/[\\/]/).pop() ?? path;
}

function yesNo(value: boolean) {
  return value ? "Yes" : "No";
}

function parseBoolean(value: unknown) {
  const normalized = String(value ?? "")
    .trim()
    .toLowerCase();

  return (
    normalized === "yes" ||
    normalized === "true" ||
    normalized === "1"
  );
}

function text(value: unknown) {
  return String(value ?? "").trim();
}

function normalizedMatchPart(value: string) {
  return value
    .normalize("NFKC")
    .trim()
    .toLowerCase();
}

function uniqueFallbackKey(
  name: string,
  itemType: string,
  variant: string,
) {
  return [
    normalizedMatchPart(name),
    normalizedMatchPart(itemType),
    normalizedMatchPart(variant),
  ].join("|||");
}

function getInfoValue(
  rows: unknown[][],
  key: string,
) {
  const match = rows.find(
    (row) =>
      text(row[0]).toLowerCase() ===
      key.toLowerCase(),
  );

  return match ? text(match[1]) : "";
}

function getRequiredSheet(
  workbook: WorkBook,
  name: string,
) {
  const sheet = workbook.Sheets[name];

  if (!sheet) {
    throw new Error(
      `This is not a valid tracker snapshot: the "${name}" sheet is missing.`,
    );
  }

  return sheet;
}

function detectSnapshotEra(
  version: number,
  exportedAt: string,
  recordedEra: string,
): DetectedSnapshotEra {
  // Version 2 explicitly records the collection era.
  if (version === 2) {
    if (
      recordedEra === "early-access" ||
      recordedEra === "full-release"
    ) {
      return recordedEra;
    }

    throw new Error(
      "The snapshot has an invalid or missing collection era.",
    );
  }

  // Version 1 snapshots only have an export timestamp.
  const exportedTime = Date.parse(exportedAt);

  if (!Number.isFinite(exportedTime)) {
    return "unknown";
  }

  return exportedTime < FULL_RELEASE_CUTOFF
    ? "early-access"
    : "unknown";
}

function parseEarlyAccessCatalogue(
  workbook: WorkBook,
): SnapshotCatalogueItem[] {
  const sheet = getRequiredSheet(
    workbook,
    "EA Catalogue",
  );

  const rows = utils.sheet_to_json<
    Record<string, unknown>
  >(sheet, {
    defval: null,
    raw: true,
  });

  const seenIds = new Set<string>();

  function readFlag(value: unknown): number {
    if (value !== 0 && value !== 1) {
      throw new Error(
        "The Early Access catalogue contains an invalid numeric flag.",
      );
    }

    return value;
  }

  return rows.map((row) => {
    const id = text(row.id);
    const familyId = text(row.family_id);
    const name = text(row.name);
    const itemType = text(row.item_type);
    const source = text(row.source);

    if (
      !id ||
      !familyId ||
      !name ||
      !itemType ||
      !source
    ) {
      throw new Error(
        "The Early Access catalogue contains an incomplete unique entry.",
      );
    }

    if (seenIds.has(id)) {
      throw new Error(
        `Duplicate Early Access unique ID "${id}".`,
      );
    }

    seenIds.add(id);

    return {
      id,
      family_id: familyId,
      name,
      base_type: text(row.base_type) || null,
      item_type: itemType,
      variant_label: text(row.variant_label) || null,
      release_version: text(row.release_version) || null,
      drop_enabled: readFlag(row.drop_enabled),
      drop_restricted: readFlag(row.drop_restricted),
      is_replica: readFlag(row.is_replica),
      has_legacy_variants: readFlag(
        row.has_legacy_variants,
      ),
      is_legacy_only: readFlag(row.is_legacy_only),
      removal_version: text(row.removal_version) || null,
      source,
    };
  });
}

function parseEarlyAccessEditions(
  workbook: WorkBook,
  catalogue: SnapshotCatalogueItem[],
): SnapshotEdition[] {
  const sheet = getRequiredSheet(
    workbook,
    "EA Editions",
  );

  const rows = utils.sheet_to_json<
    Record<string, unknown>
  >(sheet, {
    defval: null,
    raw: true,
  });

  const catalogueIds = new Set(
    catalogue.map((item) => item.id),
  );

  const seenEditions = new Set<string>();

  return rows.map((row) => {
    const variantId = text(row.variant_id);
    const edition = text(row.edition);
    const availability = text(row.availability);
    const source = text(row.source);
    const checkedAt = Number(row.checked_at);

    if (!catalogueIds.has(variantId)) {
      throw new Error(
        `Early Access edition references unknown unique "${variantId}".`,
      );
    }

    if (
      !edition ||
      !availability ||
      !source ||
      row.checked_at === null ||
      !Number.isSafeInteger(checkedAt) ||
      checkedAt < 0
    ) {
      throw new Error(
        "The Early Access catalogue contains invalid edition information.",
      );
    }

    const key = `${variantId}|||${edition}`;

    if (seenEditions.has(key)) {
      throw new Error(
        `Duplicate Early Access edition "${key}".`,
      );
    }

    seenEditions.add(key);

    return {
      variant_id: variantId,
      edition,
      availability,
      source,
      checked_at: checkedAt,
    };
  });
}

async function parseSnapshotFile(
  path: string,
): Promise<ParsedSnapshot> {
  const { workbook, fileBytes } =
  await readValidatedWorkbook(path, {
    xlsxOnly: true,
  });

const digest = await crypto.subtle.digest(
  "SHA-256",
  new Uint8Array(fileBytes).buffer,
);

const fileHash = Array.from(
  new Uint8Array(digest),
  (byte) => byte.toString(16).padStart(2, "0"),
).join("");

  const infoSheet = getRequiredSheet(
    workbook,
    "Tracker Info",
  );

  const profileSheet = getRequiredSheet(
    workbook,
    "Profiles",
  );

  const collectionSheet = getRequiredSheet(
    workbook,
    "Collection",
  );

  const infoRows =
    utils.sheet_to_json<unknown[]>(
      infoSheet,
      {
        header: 1,
        defval: "",
        raw: false,
      },
    );

  const format = getInfoValue(
    infoRows,
    "Format",
  );

  if (format !== SNAPSHOT_FORMAT) {
    throw new Error(
      "That workbook is not a PoE 2 Unique Tracker snapshot.",
    );
  }

  const version = Number(
    getInfoValue(
      infoRows,
      "Snapshot Version",
    ),
  );

  if (version !== 1 && version !== SNAPSHOT_VERSION) {
    throw new Error(
      `Snapshot version ${version || "unknown"} is not supported by this version of PoE 2 Unique Tracker.`,
    );
  }

  const exportedAt =
    getInfoValue(
      infoRows,
      "Exported At",
    );

    const era = detectSnapshotEra(
  version,
  exportedAt,
  getInfoValue(infoRows, "Collection Era"),
);

const earlyAccessCatalogue =
  version === 2
    ? parseEarlyAccessCatalogue(workbook)
    : [];

const earlyAccessEditions =
  version === 2
    ? parseEarlyAccessEditions(
        workbook,
        earlyAccessCatalogue,
      )
    : [];

  const requestedActiveProfileId =
    getInfoValue(
      infoRows,
      "Active Profile ID",
    ) || STANDARD_PROFILE_ID;

  const rawProfiles =
    utils.sheet_to_json<
      Record<string, unknown>
    >(
      profileSheet,
      {
        defval: "",
        raw: false,
      },
    );

  const profiles: SnapshotProfile[] = [];
  const seenProfileIds = new Set<string>();

  for (const row of rawProfiles) {
    const id = text(row["Profile ID"]);
    const name = text(row["Name"]);
    const kind = text(row["Kind"]);

    if (!id || !name) {
      continue;
    }

      if (
  kind !== "standard" &&
  kind !== "challenge" &&
  kind !== "early-access"
) {
  throw new Error(
    `Snapshot profile "${name}" has an invalid profile type.`,
  );
}

    if (seenProfileIds.has(id)) {
      throw new Error(
        `Snapshot contains duplicate profile ID "${id}".`,
      );
    }

    seenProfileIds.add(id);

    const parsedSortOrder =
      Number(row["Sort Order"]);

    profiles.push({
      id,
      name,
      kind,
      leagueKey: text(
        row["League Key"],
      ),
      isArchived: parseBoolean(
        row["Archived"],
      ),
      sortOrder:
        Number.isFinite(
          parsedSortOrder,
        )
          ? parsedSortOrder
          : 0,
      createdAt:
        text(row["Created At"]) ||
        new Date().toISOString(),
    });
  }

  if (
    !profiles.some(
      (profile) =>
        profile.id ===
          STANDARD_PROFILE_ID &&
        profile.kind === "standard",
    )
  ) {
    throw new Error(
      "The tracker snapshot does not contain a valid Standard collection.",
    );
  }

  const rawCollection =
    utils.sheet_to_json<
      Record<string, unknown>
    >(
      collectionSheet,
      {
        defval: "",
        raw: false,
      },
    );

  const profileIds =
    new Set(
      profiles.map(
        (profile) => profile.id,
      ),
    );

  const collection: SnapshotCollectionRow[] =
    [];

  for (const row of rawCollection) {
    const profileId =
      text(row["Profile ID"]);

    const uniqueId =
      text(row["Unique ID"]);

    if (!profileId || !uniqueId) {
      continue;
    }

    if (!profileIds.has(profileId)) {
      throw new Error(
        `Snapshot collection row references unknown profile "${profileId}".`,
      );
    }

    const flags: TrackingFlag[] = [];

    if (parseBoolean(row["Normal"])) {
      flags.push("owned");
    }

    if (parseBoolean(row["Wearing"])) {
      flags.push("wearing");
    }

    if (parseBoolean(row["Foil"])) {
      flags.push("foil");
    }

    if (
      parseBoolean(row["Foulborn"])
    ) {
      flags.push("foulborn");
    }

    if (
      parseBoolean(row["Vestigial"])
    ) {
      flags.push("vestigial");
    }

    collection.push({
      profileId,
      uniqueId,
      name: text(row["Name"]),
      baseType: text(
        row["Base Type"],
      ),
      itemType: text(
        row["Item Type"],
      ),
      variant: text(row["Variant"]),
      reviewed: parseBoolean(
        row["Reviewed"],
      ),
      flags,
    });
  }

  const earlyAccessProfileIds = new Set(
  profiles
    .filter(
      (profile) => profile.kind === "early-access",
    )
    .map((profile) => profile.id),
);

if (
  era !== "full-release" &&
  earlyAccessProfileIds.size > 0
) {
  throw new Error(
    "The snapshot contains unexpected Early Access profiles.",
  );
}

if (version === 2) {
  const frozenIds = new Set(
    earlyAccessCatalogue.map((item) => item.id),
  );

  for (const row of collection) {
    const usesEarlyAccessCatalogue =
      era === "early-access" ||
      earlyAccessProfileIds.has(row.profileId);

    if (
      usesEarlyAccessCatalogue &&
      !frozenIds.has(row.uniqueId)
    ) {
      throw new Error(
        `Early Access collection references unknown unique "${row.name}".`,
      );
    }
  }
}

  const activeProfileId =
    profiles.some(
      (profile) =>
        profile.id ===
          requestedActiveProfileId &&
(!profile.isArchived ||
  profile.kind === "early-access"),
    )
      ? requestedActiveProfileId
      : STANDARD_PROFILE_ID;

  return {
  version,
  era,
  earlyAccessCatalogue,
  earlyAccessEditions,
  fileName: fileNameFromPath(path),
    fileHash,
    path,
    exportedAt,
    activeProfileId,
    profiles,
    collection,
  };
}

async function buildTrackerSnapshotWorkbook(
  db: Database,
) {
  const profiles =
    await db.select<
      Array<{
        id: string;
        name: string;
        kind: string;
        league_key: string | null;
        is_archived: number;
        sort_order: number;
        created_at: string;
      }>
    >(`
      SELECT
        id,
        name,
        kind,
        league_key,
        is_archived,
        sort_order,
        created_at
      FROM collection_profiles
      ORDER BY
        is_archived ASC,
        sort_order ASC,
        name ASC
    `);

  if (profiles.length === 0) {
    throw new Error(
      "There are no tracker collections to export.",
    );
  }

  const era = await getCollectionEra(db);

const canonicalReady =
  await isCanonicalCatalogueReady(db);

const catalogue =
  await db.select<SnapshotCatalogueItem[]>(`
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
    ORDER BY
      v.item_type ASC,
      v.name ASC,
      COALESCE(v.variant_label, '') ASC
  `);

const hasEarlyAccessProfiles = profiles.some(
  (profile) => profile.kind === "early-access",
);

const earlyAccessCatalogue =
  era === "early-access"
    ? catalogue
    : hasEarlyAccessProfiles
      ? await db.select<SnapshotCatalogueItem[]>(`
          SELECT *
          FROM early_access_unique_variants
          ORDER BY item_type, name, variant_label
        `)
      : [];

const earlyAccessIds = new Set(
  earlyAccessCatalogue.map((item) => item.id),
);

const earlyAccessEditions =
  era === "early-access"
    ? await db.select<SnapshotEdition[]>(`
        SELECT *
        FROM unique_variant_editions
      `)
    : hasEarlyAccessProfiles
      ? await db.select<SnapshotEdition[]>(`
          SELECT *
          FROM early_access_unique_variant_editions
        `)
      : [];

const frozenEditions = earlyAccessEditions.filter(
  (edition) => earlyAccessIds.has(edition.variant_id),
);

  const reviewRows =
    await db.select<
      Array<{
        profile_id: string;
        unique_id: string;
        reviewed: number;
      }>
    >(`
      SELECT
        profile_id,
        unique_id,
        reviewed
      FROM profile_collection_review
    `);

  const trackingRows =
    await db.select<
      Array<{
        profile_id: string;
        unique_id: string;
        flag: string;
      }>
    >(`
      SELECT
        profile_id,
        unique_id,
        flag
      FROM profile_unique_tracking
    `);

  const activeRows =
    await db.select<
      Array<{ value: string }>
    >(`
      SELECT value
      FROM app_meta
      WHERE
        key =
          'active_collection_profile'
    `);

  const activeProfileId =
    activeRows[0]?.value ??
    STANDARD_PROFILE_ID;

  const reviewedByKey =
    new Map<string, boolean>();

  for (const row of reviewRows) {
    reviewedByKey.set(
      `${row.profile_id}|||${row.unique_id}`,
      row.reviewed === 1,
    );
  }

  const flagsByKey =
    new Map<string, Set<string>>();

  for (const row of trackingRows) {
    const key =
      `${row.profile_id}|||${row.unique_id}`;

    const existing =
      flagsByKey.get(key) ??
      new Set<string>();

    existing.add(row.flag);
    flagsByKey.set(key, existing);
  }

  const appVersion = await getVersion();
  const exportedAt =
    new Date().toISOString();

  const workbook =
    utils.book_new();

  const infoSheet =
    utils.aoa_to_sheet([
      ["Key", "Value"],
      ["Format", SNAPSHOT_FORMAT],
      [
        "Snapshot Version",
        String(
          SNAPSHOT_VERSION,
        ),
      ],
      ["App Version", appVersion],
      ["Collection Era", era],
      ["Exported At", exportedAt],
      [
        "Active Profile ID",
        activeProfileId,
      ],
    ]);

  utils.book_append_sheet(
    workbook,
    infoSheet,
    "Tracker Info",
  );

  const profileSheet =
    utils.json_to_sheet(
      profiles.map(
        (profile) => ({
          "Profile ID":
            profile.id,
          Name: profile.name,
          Kind: profile.kind,
          "League Key":
            profile.league_key ??
            "",
          Archived:
            yesNo(
              profile.is_archived ===
                1,
            ),
          "Sort Order":
            profile.sort_order,
          "Created At":
            profile.created_at,
        }),
      ),
    );

  utils.book_append_sheet(
    workbook,
    profileSheet,
    "Profiles",
  );

  const collectionRows =
  profiles.flatMap(
    (profile) =>
      (
        profile.kind === "early-access"
          ? earlyAccessCatalogue
          : catalogue
      ).map((item) => {
          const key =
            `${profile.id}|||${item.id}`;

          const flags =
            flagsByKey.get(key) ??
            new Set<string>();

          return {
            "Profile ID":
              profile.id,
            "Profile Name":
              profile.name,
            "Unique ID":
              item.id,
            Name: item.name,
            "Base Type":
              item.base_type ??
              "",
            "Item Type":
              item.item_type,
            Variant:
              item.variant_label ??
              "",
            Reviewed:
              yesNo(
                reviewedByKey.get(
                  key,
                ) ?? false,
              ),
            Normal:
              yesNo(
                flags.has("owned"),
              ),
            Wearing:
              yesNo(
                flags.has(
                  "wearing",
                ),
              ),
            Foil:
              yesNo(
                flags.has("foil"),
              ),
            Foulborn:
              yesNo(
                flags.has(
                  "foulborn",
                ),
              ),
            Vestigial:
              yesNo(
                flags.has(
                  "vestigial",
                ),
              ),
          };
        }),
    );

  const collectionSheet =
    utils.json_to_sheet(
      collectionRows,
    );

  utils.book_append_sheet(
    workbook,
    collectionSheet,
    "Collection",
  );

  const earlyAccessCatalogueSheet =
  utils.json_to_sheet(
    earlyAccessCatalogue,
    {
      header: [
        "id",
        "family_id",
        "name",
        "base_type",
        "item_type",
        "variant_label",
        "release_version",
        "drop_enabled",
        "drop_restricted",
        "is_replica",
        "has_legacy_variants",
        "is_legacy_only",
        "removal_version",
        "source",
      ],
    },
  );

utils.book_append_sheet(
  workbook,
  earlyAccessCatalogueSheet,
  "EA Catalogue",
);

const earlyAccessEditionsSheet =
  utils.json_to_sheet(
    frozenEditions,
    {
      header: [
        "variant_id",
        "edition",
        "availability",
        "source",
        "checked_at",
      ],
    },
  );

utils.book_append_sheet(
  workbook,
  earlyAccessEditionsSheet,
  "EA Editions",
);

  return {
    workbook,
    exportedAt,
    profileCount:
      profiles.length,
    collectionRows:
      collectionRows.length,
  };
}

function makeBackupFileName(
  exportedAt: string,
) {
  const stamp =
    exportedAt
      .replace(/\.\d{3}Z$/, "")
      .replace(/[-:T]/g, "")
      .slice(0, 14);

  const year = stamp.slice(0, 4);
  const month = stamp.slice(4, 6);
  const day = stamp.slice(6, 8);
  const hour = stamp.slice(8, 10);
  const minute = stamp.slice(10, 12);
  const second = stamp.slice(12, 14);

  return `PoE2-Tracker-Backup-${year}-${month}-${day}-${hour}${minute}${second}.xlsx`;
}

function workbookToBytes(
  workbook: ReturnType<typeof utils.book_new>,
) {
  validateWorkbookBounds(workbook);

  const workbookBytes = write(workbook, {
    bookType: "xlsx",
    type: "array",
    compression: true,
  }) as ArrayBuffer;

  const bytes = new Uint8Array(workbookBytes);

  validateWorkbookSize(bytes.byteLength);

  return bytes;
}

export async function exportTrackerSnapshot(
  db: Database,
): Promise<
  TrackerSnapshotExportSummary | null
> {
  const snapshot =
    await buildTrackerSnapshotWorkbook(
      db,
    );

  const day =
    snapshot.exportedAt.slice(
      0,
      10,
    );

  const targetPath =
    await save({
      defaultPath:
        `PoE2-Tracker-Snapshot-${day}.xlsx`,
      filters: [
        {
          name:
            "Excel Workbook",
          extensions: ["xlsx"],
        },
      ],
    });

  if (!targetPath) {
    return null;
  }

  await writeFile(
    targetPath,
    workbookToBytes(
      snapshot.workbook,
    ),
  );

  return {
    fileName:
      fileNameFromPath(
        targetPath,
      ),
    path: targetPath,
    profileCount:
      snapshot.profileCount,
    collectionRows:
      snapshot.collectionRows,
  };
}

export async function createTrackerBackup(
  db: Database,
  directory: string,
): Promise<TrackerSnapshotExportSummary> {
  const snapshot =
    await buildTrackerSnapshotWorkbook(
      db,
    );

  const fileName =
    makeBackupFileName(
      snapshot.exportedAt,
    );

  const bytes =
    workbookToBytes(
      snapshot.workbook,
    );

  const path =
    await invoke<string>(
      "write_tracker_backup",
      {
        directory,
        fileName,
        bytes:
          Array.from(bytes),
      },
    );

  return {
    fileName,
    path,
    profileCount:
      snapshot.profileCount,
    collectionRows:
      snapshot.collectionRows,
  };
}

function buildSnapshotPreview(
  source: ParsedSnapshot,
  targetEra: SnapshotEra,
  confirmedEra: SnapshotEra | null = null,
): TrackerSnapshotPreview {
  const effectiveEra =
    source.era === "unknown"
      ? confirmedEra ?? "unknown"
      : source.era;

  const restoreMode = getSnapshotRestoreMode(
    effectiveEra,
    targetEra,
  );

  const parsed =
    restoreMode === "early-access-only"
      ? convertEarlyAccessSnapshot(source)
      : source;

  return {
    restoreMode,
    version: source.version,
    era: source.era,
    confirmedEra,
    targetEra,
    fileName: parsed.fileName,
    path: parsed.path,
    fileHash: source.fileHash,
    exportedAt: parsed.exportedAt,
    activeProfileId: parsed.activeProfileId,
    collectionRows: parsed.collection.length,
    profiles: parsed.profiles.map((profile) => ({
      id: profile.id,
      name: profile.name,
      kind: profile.kind,
      isArchived: profile.isArchived,
    })),
  };
}

export async function chooseTrackerSnapshot(
  db: Database,
): Promise<TrackerSnapshotPreview | null> {
  const selected =
    await open({
      multiple: false,
      directory: false,
      filters: [
        {
          name:
            "PoE 2 Unique Tracker Snapshot",
          extensions: ["xlsx"],
        },
      ],
    });

  if (
    !selected ||
    Array.isArray(selected)
  ) {
    return null;
  }

  const source = await parseSnapshotFile(selected);

return buildSnapshotPreview(
  source,
  await getCollectionEra(db),
);
}

export async function confirmTrackerSnapshotEra(
  db: Database,
  preview: TrackerSnapshotPreview,
  selectedEra: SnapshotEra,
): Promise<TrackerSnapshotPreview> {
  const source = await parseSnapshotFile(
    preview.path,
  );

  if (
    source.fileHash !== preview.fileHash ||
    source.era !== "unknown" ||
    source.version !== preview.version ||
    source.exportedAt !== preview.exportedAt
  ) {
    throw new Error(
      "The snapshot has changed. Please select it again.",
    );
  }

  return buildSnapshotPreview(
    source,
    await getCollectionEra(db),
    selectedEra,
  );
}

export async function restoreTrackerSnapshot(
  db: Database,
  preview: TrackerSnapshotPreview,
): Promise<TrackerSnapshotRestoreSummary> {
  const source = await parseSnapshotFile(preview.path);
const targetEra = await getCollectionEra(db);

const effectiveEra =
  source.era === "unknown"
    ? preview.confirmedEra ?? "unknown"
    : source.era;

const restoreMode = getSnapshotRestoreMode(
  effectiveEra,
  targetEra,
);

if (
  source.fileHash !== preview.fileHash ||
  source.era !== preview.era ||
  source.version !== preview.version ||
  source.exportedAt !== preview.exportedAt ||
  targetEra !== preview.targetEra ||
  restoreMode !== preview.restoreMode
) {
  throw new Error(
    "The snapshot restore mode has changed. Please select the snapshot again.",
  );
}

if (restoreMode === "unknown") {
  throw new Error(
    "The collection era must be confirmed before restoring this snapshot.",
  );
}

const earlyAccessOnly =
  restoreMode === "early-access-only";

const parsed = earlyAccessOnly
  ? convertEarlyAccessSnapshot(source)
  : source;

const hasEarlyAccessProfiles =
  parsed.profiles.some(
    (profile) => profile.kind === "early-access",
  );

let frozenCatalogue =
  parsed.earlyAccessCatalogue;

let frozenEditions =
  parsed.earlyAccessEditions;

// Older snapshots do not contain catalogue metadata.
// Use an existing frozen catalogue if available.
if (earlyAccessOnly && parsed.version === 1) {
  const tables = await db.select<
    { name: string }[]
  >(`
    SELECT name
    FROM sqlite_master
    WHERE type = 'table'
      AND name IN (
        'early_access_unique_variants',
        'early_access_unique_variant_editions'
      )
  `);

  if (tables.length !== 2) {
  throw new Error(
    "This version 1 snapshot does not contain the historical catalogue information required for Early Access restoration. Restore a version 2 snapshot containing an Early Access catalogue first. No collections were changed.",
  );
}

  frozenCatalogue =
    await db.select<SnapshotCatalogueItem[]>(`
      SELECT *
      FROM early_access_unique_variants
    `);

  frozenEditions =
    await db.select<SnapshotEdition[]>(`
      SELECT *
      FROM early_access_unique_variant_editions
    `);
}

const frozenIds = new Set(
  frozenCatalogue.map((item) => item.id),
);

const earlyAccessProfileIds = new Set(
  parsed.profiles
    .filter(
      (profile) => profile.kind === "early-access",
    )
    .map((profile) => profile.id),
);

  const currentCatalogue =
    await db.select<
      Array<{
        id: string;
        name: string;
        item_type: string;
        variant_label: string | null;
      }>
    >(`
      SELECT
        v.id,
        v.name,
        v.item_type,
        v.variant_label
      FROM unique_variants v
      WHERE
        v.source IN (
          'poewiki',
          'built-in-special'
        )
        AND NOT (
          v.source = 'poewiki'
          AND EXISTS (
            SELECT 1
            FROM unique_variants special
            WHERE
              special.family_id =
                v.family_id
              AND special.source =
                'built-in-special'
          )
        )
    `);

  const knownIds =
    new Set(
      currentCatalogue.map(
        (item) => item.id,
      ),
    );

  const fallbackIds =
    new Map<string, string[]>();

  for (const item of currentCatalogue) {
    const key =
      uniqueFallbackKey(
        item.name,
        item.item_type,
        item.variant_label ??
          "",
      );

    const existing =
      fallbackIds.get(key) ?? [];

    existing.push(item.id);
    fallbackIds.set(
      key,
      existing,
    );
  }

  let remappedUniqueIds = 0;
  let skippedUnknownUniques = 0;

  const resolvedRows =
    new Map<
      string,
      SnapshotCollectionRow & {
        resolvedUniqueId: string;
      }
    >();

  for (
    const row of
    parsed.collection
  ) {
    let resolvedUniqueId = row.uniqueId;

const isEarlyAccessRow =
  earlyAccessProfileIds.has(row.profileId);

if (isEarlyAccessRow && !frozenIds.has(row.uniqueId)) {
  throw new Error(
    `The frozen Early Access catalogue does not contain "${row.name}". No collections were changed.`,
  );
}

if (
  !isEarlyAccessRow &&
  !knownIds.has(resolvedUniqueId)
) {
      const fallback =
        fallbackIds.get(
          uniqueFallbackKey(
            row.name,
            row.itemType,
            row.variant,
          ),
        );

      if (
        fallback?.length === 1
      ) {
        resolvedUniqueId =
          fallback[0];
        remappedUniqueIds += 1;
      } else {
        if (row.flags.length > 0) {
  throw new Error(
    `Could not safely restore ownership of "${row.name}". No collections were changed.`,
  );
}

skippedUnknownUniques += 1;
continue;
      }
    }

    if (
  resolvedRows.has(
    `${row.profileId}|||${resolvedUniqueId}`,
  )
) {
  throw new Error(
    `Multiple snapshot rows resolve to "${row.name}" in the same collection. No collections were changed.`,
  );
}

    resolvedRows.set(
      `${row.profileId}|||${resolvedUniqueId}`,
      {
        ...row,
        resolvedUniqueId,
      },
    );
  }

  const earlyAccessFilter = `
  SELECT id
  FROM collection_profiles
  WHERE kind = 'early-access'
`;

const profileFilter = earlyAccessOnly
  ? `WHERE profile_id IN (${earlyAccessFilter})`
  : "";

const rolloverFilter = earlyAccessOnly
  ? `WHERE archived_profile_id IN (${earlyAccessFilter})
       OR new_league_key IN (${earlyAccessFilter})`
  : "";

const statements: SqliteTransactionStatement[] = [
  {
    sql: `
      DELETE FROM profile_unique_tracking
      ${profileFilter}
    `,
  },
  {
    sql: `
      DELETE FROM profile_collection_review
      ${profileFilter}
    `,
  },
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
  {
    sql: `
      DELETE FROM import_review_progress
      ${profileFilter}
    `,
  },
  {
    sql: `
      DELETE FROM league_rollover_changes
      WHERE rollover_id IN (
        SELECT id
        FROM league_rollovers
        ${rolloverFilter}
      )
    `,
  },
  {
    sql: `
      DELETE FROM league_rollovers
      ${rolloverFilter}
    `,
  },
  {
    sql: `
      DELETE FROM collection_profiles
      ${earlyAccessOnly
        ? "WHERE kind = 'early-access'"
        : ""}
    `,
  },
];

if (targetEra === "full-release") {
  statements.push(
    {
      sql: `
        CREATE TABLE IF NOT EXISTS
          early_access_unique_variants AS
        SELECT *
        FROM unique_variants
        WHERE 0
      `,
    },
    {
      sql: `
        CREATE UNIQUE INDEX IF NOT EXISTS
          early_access_variant_id
        ON early_access_unique_variants (id)
      `,
    },
    {
      sql: `
        CREATE TABLE IF NOT EXISTS
          early_access_unique_variant_editions AS
        SELECT *
        FROM unique_variant_editions
        WHERE 0
      `,
    },
    {
      sql: `
        CREATE UNIQUE INDEX IF NOT EXISTS
          early_access_edition_id
        ON early_access_unique_variant_editions (
          variant_id,
          edition
        )
      `,
    },
    {
      sql: "DELETE FROM early_access_unique_variant_editions",
    },
    {
      sql: "DELETE FROM early_access_unique_variants",
    },
  );

  if (hasEarlyAccessProfiles) {
    for (const item of frozenCatalogue) {
      statements.push({
        sql: `
          INSERT INTO early_access_unique_variants (
            id,
            family_id,
            name,
            base_type,
            item_type,
            variant_label,
            release_version,
            drop_enabled,
            drop_restricted,
            is_replica,
            has_legacy_variants,
            is_legacy_only,
            removal_version,
            source
          )
          VALUES (
            ?, ?, ?,
            NULLIF(?, ''),
            ?,
            NULLIF(?, ''),
            NULLIF(?, ''),
            ?, ?, ?, ?, ?,
            NULLIF(?, ''),
            ?
          )
        `,
        params: [
          item.id,
          item.family_id,
          item.name,
          item.base_type ?? "",
          item.item_type,
          item.variant_label ?? "",
          item.release_version ?? "",
          String(item.drop_enabled),
          String(item.drop_restricted),
          String(item.is_replica),
          String(item.has_legacy_variants),
          String(item.is_legacy_only),
          item.removal_version ?? "",
          item.source,
        ],
      });
    }

    for (const edition of frozenEditions) {
      statements.push({
        sql: `
          INSERT INTO early_access_unique_variant_editions (
            variant_id,
            edition,
            availability,
            source,
            checked_at
          )
          VALUES (?, ?, ?, ?, ?)
        `,
        params: [
          edition.variant_id,
          edition.edition,
          edition.availability,
          edition.source,
          String(edition.checked_at),
        ],
      });
    }
  }
}

  for (
    const profile of
    parsed.profiles
  ) {
    statements.push({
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
        VALUES (
          ?,
          ?,
          ?,
          NULLIF(?, ''),
          ?,
          ?,
          ?
        )
      `,
      params: [
        profile.id,
        profile.name,
        profile.kind,
        profile.leagueKey,
        profile.isArchived
          ? "1"
          : "0",
        String(
          profile.sortOrder,
        ),
        profile.createdAt,
      ],
    });
  }

  let restoredTrackingFlags = 0;

  for (
    const row of
    resolvedRows.values()
  ) {
    if (row.reviewed) {
      statements.push({
        sql: `
          INSERT OR REPLACE INTO profile_collection_review (
            profile_id,
            unique_id,
            reviewed
          )
          VALUES (?, ?, 1)
        `,
        params: [
          row.profileId,
          row.resolvedUniqueId,
        ],
      });
    }

    for (
      const flag of
      row.flags
    ) {
      statements.push({
        sql: `
          INSERT OR REPLACE INTO profile_unique_tracking (
            profile_id,
            unique_id,
            flag
          )
          VALUES (?, ?, ?)
        `,
        params: [
          row.profileId,
          row.resolvedUniqueId,
          flag,
        ],
      });

      restoredTrackingFlags +=
        1;
    }
  }

  if (!earlyAccessOnly) {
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

  statements.push(
    {
      sql: "DELETE FROM imported_collection",
    },
    {
      sql: "DELETE FROM unique_tracking",
    },
    {
      sql: "DELETE FROM collection_review",
    },
    ...existingImportTables.map((table) => ({
      sql: `DELETE FROM ${table.name}`,
    })),
  );

  statements.push(
    {
      sql: `
        INSERT OR REPLACE INTO app_meta (
          key,
          value
        )
        VALUES (
          'active_collection_profile',
          ?
        )
      `,
      params: [
        parsed.activeProfileId,
      ],
    },
    {
      sql: `
        INSERT OR REPLACE INTO app_meta (
          key,
          value
        )
        VALUES (
          'collection_profiles_migrated_v1',
          'yes'
        )
      `,
    },
    {
      sql: `
        INSERT OR REPLACE INTO app_meta (
          key,
          value
        )
        VALUES (
          'source_file',
          ?
        )
      `,
      params: [
        parsed.fileName,
      ],
    },
    {
      sql: `
        DELETE FROM app_meta
        WHERE key =
          'source_import_mode'
      `,
    },
    {
      sql: `
        INSERT OR REPLACE INTO app_meta (
          key,
          value
        )
        VALUES (
          'pending_tracker_discovery_notices_v1',
          '[]'
        )
      `,
    },
    {
      sql: `
        INSERT OR REPLACE INTO app_meta (
          key,
          value
        )
        VALUES (
          'pending_new_league_detections_v1',
          '[]'
        )
      `,
    },
  );
}

  await invoke(
    "execute_sqlite_transaction",
    {
      statements,
      commit: true,
    },
  );

  return {
    fileName:
      parsed.fileName,
    profileCount:
      parsed.profiles.length,
    collectionRows:
      resolvedRows.size,
    restoredTrackingFlags,
    remappedUniqueIds,
    skippedUnknownUniques,
    activeProfileId:
      parsed.activeProfileId,
  };
}
