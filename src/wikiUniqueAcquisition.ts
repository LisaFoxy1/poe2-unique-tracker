import { fetch } from "@tauri-apps/plugin-http";

type WikiParseResponse = {
  error?: {
    info?: string;
  };
  parse?: {
    text?: string;
  };
};

export async function fetchUniqueAcquisition(
  uniqueId: string,
  uniqueName: string
): Promise<string[]> {
  const pageId = /^poewiki:(\d+):/.exec(uniqueId)?.[1];

  const params = new URLSearchParams({
    action: "parse",
    format: "json",
    formatversion: "2",
    prop: "text",
    redirects: "1",
  });

  if (pageId) {
    params.set("pageid", pageId);
  } else {
    params.set("page", uniqueName);
  }

  const response = await fetch(
    `https://www.poe2wiki.net/w/api.php?${params.toString()}`
  );

  if (!response.ok) {
    throw new Error("Could not retrieve Wiki acquisition information.");
  }

  const data = (await response.json()) as WikiParseResponse;

  if (data.error) {
    throw new Error(data.error.info ?? "Wiki lookup failed.");
  }

  if (!data.parse?.text) {
    return [];
  }

  const template = document.createElement("template");
  template.innerHTML = data.parse.text;

  template.content
  .querySelectorAll(
    "script, style, iframe, object, embed, .mw-editsection, sup.reference, .item-box"
  )
  .forEach((element) => element.remove());

  template.content
    .querySelectorAll("br")
    .forEach((element) => {
      element.replaceWith(document.createTextNode(" "));
    });

  const blocks = template.content.querySelectorAll(
    "h2, h3, h4, h5, h6, p, li, tr"
  );

  const lines: string[] = [];

  let insideAcquisition = false;
  let acquisitionHeadingLevel = 2;

  function cleanText(text: string | null): string {
    return (text ?? "").replace(/\s+/g, " ").trim();
  }

  for (const block of Array.from(blocks)) {
    const tag = block.tagName.toLowerCase();
    const text = cleanText(block.textContent);

    if (/^h[2-6]$/.test(tag)) {
      const level = Number(tag[1]);

      if (
        !insideAcquisition &&
        text.toLowerCase() === "item acquisition"
      ) {
        insideAcquisition = true;
        acquisitionHeadingLevel = level;
        continue;
      }

      if (
        insideAcquisition &&
        level <= acquisitionHeadingLevel
      ) {
        break;
      }
    }

    if (!insideAcquisition || !text) {
      continue;
    }

    if (
      tag !== "tr" &&
      block.parentElement?.closest("tr, li")
    ) {
      continue;
    }

    if (tag === "tr") {
      const cells = Array.from(block.children)
        .filter((cell) =>
          ["TD", "TH"].includes(cell.tagName)
        )
        .map((cell) => cleanText(cell.textContent))
        .filter(Boolean);

      if (cells.length > 0) {
        lines.push(cells.join(" — "));
      }
    } else {
      lines.push(text);
    }
  }

  return lines;
}