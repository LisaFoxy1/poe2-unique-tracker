import { fetch } from "@tauri-apps/plugin-http";

type LeagueStatus = "active" | "ended" | "unknown";

type LeagueScheduleEntry = {
  id: string;
  status: LeagueStatus;
};

function cleanText(text: string | null): string {
  return (text ?? "").replace(/\s+/g, " ").trim();
}

function parseWikiDate(value: string): number | null {
  const match = /^(\d{4})-(\d{2})-(\d{2})\s+(\d{1,2}):(\d{2}):(\d{2})\s+(AM|PM)$/i.exec(
    value
  );

  if (!match) {
    return null;
  }

  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const hour = Number(match[4]);
  const minute = Number(match[5]);
  const second = Number(match[6]);

  if (
    month < 1 || month > 12 ||
    day < 1 || day > 31 ||
    hour < 1 || hour > 12 ||
    minute > 59 || second > 59
  ) {
    return null;
  }

  const hour24 =
    (hour % 12) +
    (match[7].toUpperCase() === "PM" ? 12 : 0);

  const timestamp = Date.UTC(
    year,
    month - 1,
    day,
    hour24,
    minute,
    second
  );

  const date = new Date(timestamp);

  if (
    date.getUTCFullYear() !== year ||
    date.getUTCMonth() !== month - 1 ||
    date.getUTCDate() !== day
  ) {
    return null;
  }

  return timestamp;
}

export async function fetchChallengeLeagueSchedule(): Promise<
  LeagueScheduleEntry[]
> {
  const params = new URLSearchParams({
    action: "parse",
    page: "League",
    prop: "text",
    format: "json",
    formatversion: "2",
    redirects: "1",
  });

  const response = await fetch(
    `https://www.poe2wiki.net/w/api.php?${params.toString()}`
  );

  if (!response.ok) {
    throw new Error("Could not retrieve the Wiki league schedule.");
  }

  const data = (await response.json()) as {
    parse?: {
      text?: string;
    };
  };

  if (!data.parse?.text) {
    throw new Error("Wiki league schedule was unavailable.");
  }

  const template = document.createElement("template");
  template.innerHTML = data.parse.text;

  template.content
    .querySelectorAll("sup.reference, .mw-editsection")
    .forEach((element) => element.remove());

  const table = Array.from(
    template.content.querySelectorAll("table")
  ).find((table) => {
    const headers = Array.from(table.rows[0]?.cells ?? [])
      .map((cell) => cleanText(cell.textContent).toLowerCase());

    return (
      headers[0] === "challenge league" &&
      headers[1] === "release date" &&
      headers[2] === "end date"
    );
  });

  if (!table) {
    throw new Error("Could not find the challenge league table.");
  }

  const leagues = new Map<string, LeagueStatus>();
  const now = Date.now();

  for (const row of Array.from(table.rows).slice(1)) {
    if (row.cells.length < 3) {
      continue;
    }

    const id = cleanText(row.cells[0].textContent)
      .replace(/\s+league$/i, "");

    if (!id) {
      continue;
    }

    const releaseDate = parseWikiDate(
      cleanText(row.cells[1].textContent)
    );

    const endText = cleanText(row.cells[2].textContent);
    const endDate = endText ? parseWikiDate(endText) : null;

    let status: LeagueStatus = "unknown";

    if (
      releaseDate !== null &&
      releaseDate <= now &&
      (!endText || (
        endDate !== null &&
        endDate >= releaseDate
      ))
    ) {
      status =
        endDate !== null && endDate <= now
          ? "ended"
          : "active";
    }

    // Duplicate league names cannot reliably establish status.
    leagues.set(
      id,
      leagues.has(id) ? "unknown" : status
    );
  }

  const result = Array.from(leagues, ([id, status]) => ({
    id,
    status,
  }));

  console.table(result);

  return result;
}