import { useEffect, useState } from "react";
import { openUrl } from "@tauri-apps/plugin-opener";

import {
  getPriceSnapshot,
  type PriceSnapshot,
  type PriceCurrency,
  type PriceItem,
  type PriceLeague,
} from "./priceSnapshot";

type UniquePricePanelProps = {
  unique: {
    name: string;
    baseType: string | null;
    variantLabel: string | null;
    isLegacyOnly?: boolean;
  };
  collectionName: string;
};

type CorruptionFilter =
  | "any"
  | "uncorrupted"
  | "corrupted";

  const PRICE_CURRENCY_KEY = "poe2-tracker.price-currency";
const PRICE_CORRUPTION_KEY = "poe2-tracker.price-corruption";

function readCurrencyPreference(): PriceCurrency {
  try {
    const value = window.localStorage.getItem(
      PRICE_CURRENCY_KEY
    );

    if (
      value === "exalted" ||
      value === "chaos" ||
      value === "divine"
    ) {
      return value;
    }
  } catch {
    // Use the default preference.
  }

  return "exalted";
}

function readCorruptionPreference(): CorruptionFilter {
  try {
    const value = window.localStorage.getItem(
      PRICE_CORRUPTION_KEY
    );

    if (
      value === "any" ||
      value === "uncorrupted" ||
      value === "corrupted"
    ) {
      return value;
    }
  } catch {
    // Use the default preference.
  }

  return "uncorrupted";
}

const CURRENCY_NAMES: Record<PriceCurrency, string> = {
  exalted: "Exalted Orbs",
  chaos: "Chaos Orbs",
  divine: "Divine Orbs",
};

const CATEGORY_PATHS = new Map([
  ["UniqueWeapons", "unique-weapons"],
  ["UniqueArmours", "unique-armours"],
  ["UniqueAccessories", "unique-accessories"],
  ["UniqueFlasks", "unique-flasks"],
  ["UniqueCharms", "unique-charms"],
  ["UniqueJewels", "unique-jewels"],
  ["UniqueSanctumRelics", "unique-relics"],
  ["UniqueTablets", "unique-tablets"],
]);

function normalize(value: string) {
  return value.trim().toLowerCase();
}

function getPoeNinjaUrl(
  league: PriceLeague,
  item: PriceItem,
): string | null {
  const category = CATEGORY_PATHS.get(item.category);

  if (
    !category ||
    !/^[a-z0-9 -]+$/i.test(league.id) ||
    !/^[a-z0-9-]+$/i.test(item.detailsId)
  ) {
    return null;
  }

  const leagueSlug = league.id
    .toLowerCase()
    .replace(/[ -]/g, "");

  if (!leagueSlug) {
    return null;
  }

  return (
    `https://poe.ninja/poe2/economy/` +
    `${leagueSlug}/${category}/${item.detailsId}`
  );
}

export default function UniquePricePanel({
  unique,
  collectionName,
}: UniquePricePanelProps) {
  const [snapshot, setSnapshot] =
    useState<PriceSnapshot | null>(null);

  const [loading, setLoading] = useState(true);
  const [error, setError] = useState("");
  const [linkError, setLinkError] = useState("");

  const [leagueId, setLeagueId] = useState("");

  const [currency, setCurrency] =
  useState<PriceCurrency>(readCurrencyPreference);

const [corruption, setCorruption] =
  useState<CorruptionFilter>(readCorruptionPreference);

useEffect(() => {
  try {
    window.localStorage.setItem(
      PRICE_CURRENCY_KEY,
      currency,
    );

    window.localStorage.setItem(
      PRICE_CORRUPTION_KEY,
      corruption,
    );
  } catch {
    console.warn("Could not save pricing preferences.");
  }
}, [currency, corruption]);

  useEffect(() => {
    let cancelled = false;

    setLoading(true);
    setError("");

    getPriceSnapshot()
      .then(data => {
        if (cancelled) return;

        setSnapshot(data);

        const matchingLeague = data.leagues.find(
          league => league.name === collectionName,
        );

        setLeagueId(matchingLeague?.id ?? "");
      })
      .catch(error => {
        if (!cancelled) {
          setError(
            error instanceof Error
              ? error.message
              : String(error)
          );
        }
      })
      .finally(() => {
        if (!cancelled) {
          setLoading(false);
        }
      });

    return () => {
      cancelled = true;
    };
  }, [collectionName]);

  const selectedLeague = snapshot?.leagues.find(
    league => league.id === leagueId,
  );

  const matches =
    unique.isLegacyOnly || unique.variantLabel
      ? []
      : selectedLeague?.items.filter(
          item =>
            unique.baseType !== null &&
            normalize(item.name) === normalize(unique.name) &&
            normalize(item.baseType) === normalize(unique.baseType) &&
            item.variant === null,
        ) ?? [];

  const groups = [
    { value: false, label: "Uncorrupted" },
    { value: true, label: "Corrupted" },
    { value: null, label: "Unknown corruption status" },
  ].filter(group => {
    if (corruption === "any") {
      return (
        group.value !== null ||
        matches.some(item => item.corrupted === null)
      );
    }

    return group.value === (corruption === "corrupted");
  });

  async function openPoeNinja(url: string) {
    try {
      setLinkError("");
      await openUrl(url);
    } catch {
      setLinkError("Could not open the poe.ninja page.");
    }
  }

  return (
    <div className="unique-details-section">
      <h3>Estimated market price</h3>

      {loading ? (
        <p>Loading price information...</p>
      ) : error || !snapshot ? (
        <p className="error-message">
          Could not retrieve price information: {error}
        </p>
      ) : (
        <>
          <div className="unique-price-controls">
            <label>
              League

              <select
                value={leagueId}
                onChange={event =>
                  setLeagueId(event.target.value)
                }
              >
                <option value="">Select league</option>

                {snapshot.leagues.map(league => (
                  <option key={league.id} value={league.id}>
                    {league.name}
                    {league.status === "no-data"
                      ? " (No price data)"
                      : ""}
                  </option>
                ))}
              </select>
            </label>

            <label>
              Currency equivalent

              <select
                value={currency}
                onChange={event =>
                  setCurrency(
                    event.target.value as PriceCurrency,
                  )
                }
              >
                <option value="exalted">Exalted Orbs</option>
                <option value="chaos">Chaos Orbs</option>
                <option value="divine">Divine Orbs</option>
              </select>
            </label>

            <label>
              Corruption

              <select
                value={corruption}
                onChange={event =>
                  setCorruption(
                    event.target.value as CorruptionFilter,
                  )
                }
              >
                <option value="any">Any</option>
                <option value="uncorrupted">Uncorrupted</option>
                <option value="corrupted">Corrupted</option>
              </select>
            </label>
          </div>

          {!selectedLeague ? (
            <p>Select a league to view its prices.</p>
          ) : selectedLeague.status === "no-data" ? (
            <p>Price data is unavailable for this league.</p>
          ) : matches.length === 0 ? (
            <p>No verified price estimate for this item.</p>
          ) : (
            groups.map(group => {
              const rows = matches.filter(
                item => item.corrupted === group.value,
              );

              const match =
                rows.length === 1 ? rows[0] : null;

              const price = match?.prices[currency] ?? null;

              const url = match
                ? getPoeNinjaUrl(selectedLeague, match)
                : null;

              return (
                <div
                  className="unique-price-result"
                  key={group.label}
                >
                  <p>{group.label}</p>

                  {price === null ? (
                    <p>
                      No verified price estimate available.
                    </p>
                  ) : (
                    <>
                      <div className="unique-price-value">
                        ≈ {price.toLocaleString(undefined, {
                          maximumSignificantDigits: 3,
                        })} {CURRENCY_NAMES[currency]}
                      </div>

                      {match?.listingCount != null && (
                        <p>
                          Reported listings:{" "}
                          {match.listingCount.toLocaleString()}
                        </p>
                      )}
                    </>
                  )}

                  {url && (
                    <button
                      type="button"
                      className="settings-button"
                      onClick={() => void openPoeNinja(url)}
                    >
                      Open on poe.ninja
                    </button>
                  )}
                </div>
              );
            })
          )}

          {linkError && (
            <p className="error-message">{linkError}</p>
          )}

          <p className="unique-details-source">
            Source: poe.ninja. Approximate market value,
            not a guaranteed sale price.
          </p>

          <p className="unique-details-source">
            Snapshot retrieved:{" "}
            {new Date(snapshot.fetchedAt).toLocaleString()}
          </p>

          {snapshot.cacheStatus === "fallback" && (
  <p className="unique-price-warning">
    Could not refresh prices. Showing the last saved snapshot.
  </p>
)}

{Date.now() - Date.parse(snapshot.fetchedAt) >
  48 * 60 * 60 * 1000 && (
    <p className="unique-price-warning">
      These price estimates are more than 48 hours old.
    </p>
)}
        </>
      )}
    </div>
  );
}