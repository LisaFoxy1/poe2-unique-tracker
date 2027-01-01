import { fetch } from "@tauri-apps/plugin-http";

const PRICE_URL =
  "https://lisafoxy1.github.io/poe2-price-data/prices.json";

const MAX_SIZE = 10 * 1024 * 1024;
const PRICE_CACHE_KEY = "poe2-tracker.price-snapshot.v1";

export type PriceCurrency =
  | "exalted"
  | "chaos"
  | "divine";

export type PriceItem = {
category: string;
  name: string;
  baseType: string;
  detailsId: string;
  variant: string | number | null;
  corrupted: boolean | null;
  listingCount: number | null;
  prices: Record<PriceCurrency, number | null>;
};

export type PriceLeague = {
  id: string;
  name: string;
  status: "ok" | "no-data";
  items: PriceItem[];
};

export type PriceSnapshot = {
  fetchedAt: string;
  currentLeague: string;
  leagues: PriceLeague[];
  cacheStatus?: "revalidated" | "fallback";
};

function isRecord(
  value: unknown,
): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

function isText(value: unknown): value is string {
  return (
    typeof value === "string" &&
    value.length > 0 &&
    value.length <= 300
  );
}

function isPrice(value: unknown): value is number {
  return (
    typeof value === "number" &&
    Number.isFinite(value) &&
    value > 0
  );
}

function parsePriceSnapshot(data: unknown): PriceSnapshot {
  if (
    !isRecord(data) ||
    data.schemaVersion !== 1 ||
    data.source !== "poe.ninja" ||
    !isText(data.fetchedAt) ||
    !Number.isFinite(Date.parse(data.fetchedAt)) ||
    !isText(data.currentLeague) ||
    !Array.isArray(data.leagues) ||
    data.leagues.length > 50
  ) {
    throw new Error("Invalid price snapshot");
  }

  const leagues: PriceLeague[] = [];

  for (const league of data.leagues) {
    if (
      !isRecord(league) ||
      !isText(league.id) ||
      !isText(league.name) ||
      !Array.isArray(league.categories) ||
      league.categories.length > 8
    ) {
      throw new Error("Invalid price league");
    }

    const items: PriceItem[] = [];

    for (const category of league.categories) {
      if (
        !isRecord(category) ||
        !isText(category.category) ||
        !Array.isArray(category.items) ||
        category.items.length > 30000
      ) {
        throw new Error("Invalid price category");
      }

      for (const item of category.items) {
        if (
          !isRecord(item) ||
          !isText(item.name) ||
          !isText(item.baseType) ||
          !isText(item.detailsId) ||
          !isRecord(item.prices)
        ) {
          throw new Error("Invalid price entry");
        }

        const variant = item.variant;

        if (
          variant !== null &&
          !isText(variant) &&
          !(typeof variant === "number" &&
            Number.isSafeInteger(variant))
        ) {
          throw new Error("Invalid price variant");
        }

        items.push({
          category: category.category,
          name: item.name,
          baseType: item.baseType,
          detailsId: item.detailsId,
          variant,

          corrupted:
            typeof item.corrupted === "boolean"
              ? item.corrupted
              : null,

          listingCount:
            typeof item.listingCount === "number" &&
            Number.isSafeInteger(item.listingCount) &&
            item.listingCount >= 0
              ? item.listingCount
              : null,

          prices: {
            exalted: isPrice(item.prices.exalted)
              ? item.prices.exalted
              : null,

            chaos: isPrice(item.prices.chaos)
              ? item.prices.chaos
              : null,

            divine: isPrice(item.prices.divine)
              ? item.prices.divine
              : null,
          },
        });
      }
    }

    leagues.push({
      id: league.id,
      name: league.name,
      status: items.length > 0 ? "ok" : "no-data",
      items,
    });
  }

  if (!leagues.some(
  league =>
    league.id === data.currentLeague &&
    league.items.some(item =>
      Object.values(item.prices).some(isPrice)
    )
)) {
  throw new Error("Snapshot contains no current league prices");
}

  return {
    fetchedAt: data.fetchedAt,
    currentLeague: data.currentLeague,
    leagues,
  };
}

type CachedPriceSnapshot = {
  snapshot: PriceSnapshot;
  etag: string | null;
};

function validETag(value: unknown): string | null {
  return (
    typeof value === "string" &&
    /^(?:W\/)?"[\x21\x23-\x7E]{0,250}"$/.test(value)
  )
    ? value
    : null;
}

function readPriceCache(): CachedPriceSnapshot | null {
  try {
    const stored = window.localStorage.getItem(
      PRICE_CACHE_KEY
    );

    if (!stored) {
      return null;
    }

    const cache = JSON.parse(stored);

    if (
      typeof cache.raw !== "string" ||
      cache.raw.length > MAX_SIZE ||
      new TextEncoder().encode(cache.raw).byteLength > MAX_SIZE
    ) {
      return null;
    }

    return {
      snapshot: parsePriceSnapshot(JSON.parse(cache.raw)),
      etag: validETag(cache.etag),
    };
  } catch {
    return null;
  }
}

function savePriceCache(
  raw: string,
  etag: string | null,
) {
  try {
    window.localStorage.setItem(
      PRICE_CACHE_KEY,
      JSON.stringify({
        raw,
        etag: validETag(etag),
      }),
    );
  } catch {
    console.warn("Could not save local price cache.");
  }
}

async function downloadPriceSnapshot(
  cached: CachedPriceSnapshot | null,
): Promise<PriceSnapshot> {
  const controller = new AbortController();

  const timeout = window.setTimeout(
    () => controller.abort(),
    20000,
  );

  try {
    const response = await fetch(PRICE_URL, {
  maxRedirections: 0,
  connectTimeout: 10000,
  signal: controller.signal,

  headers: cached?.etag
    ? { "If-None-Match": cached.etag }
    : undefined,
});

if (response.status === 304 && cached) {
  return {
    ...cached.snapshot,
    cacheStatus: "revalidated",
  };
}

    if (
      !response.ok ||
      !response.headers.get("content-type")?.includes("application/json") ||
      !response.body
    ) {
      throw new Error("Could not retrieve price snapshot");
    }

    const reader = response.body.getReader();
    const decoder = new TextDecoder("utf-8", { fatal: true });

    let totalSize = 0;
    let json = "";

    try {
      while (true) {
        const { done, value } = await reader.read();

        if (done) {
          break;
        }

        totalSize += value.byteLength;

        if (totalSize > MAX_SIZE) {
          await reader.cancel();
          throw new Error("Price snapshot is too large");
        }

        json += decoder.decode(value, { stream: true });
      }

      json += decoder.decode();
    } finally {
      reader.releaseLock();
    }

    const snapshot = parsePriceSnapshot(JSON.parse(json));

if (
  cached &&
  Date.parse(snapshot.fetchedAt) <
    Date.parse(cached.snapshot.fetchedAt)
) {
  throw new Error("Received an older price snapshot");
}

savePriceCache(
  json,
  response.headers.get("etag"),
);

return snapshot;
  } finally {
    window.clearTimeout(timeout);
    controller.abort();
  }
}

async function loadPriceSnapshot(): Promise<PriceSnapshot> {
  const cached = readPriceCache();

  try {
    return await downloadPriceSnapshot(cached);
  } catch (error) {
    if (cached) {
      console.warn("Using previously saved price data.");

      return {
        ...cached.snapshot,
        cacheStatus: "fallback",
      };
    }

    throw error;
  }
}

let snapshotPromise: Promise<PriceSnapshot> | null = null;

export function getPriceSnapshot(): Promise<PriceSnapshot> {
  if (!snapshotPromise) {
    snapshotPromise = loadPriceSnapshot();
  }

  return snapshotPromise;
}