import { fetch } from "@tauri-apps/plugin-http";

type WikiImageResponse = {
  error?: {
    info?: string;
  };
  query?: {
    pages?: Array<{
      imageinfo?: Array<{
        url?: string;
        mime?: string;
      }>;
    }>;
  };
};

export async function fetchUniqueImage(
  uniqueName: string
): Promise<Blob | null> {
  const params = new URLSearchParams({
    action: "query",
    format: "json",
    formatversion: "2",
    titles: `File:${uniqueName} inventory icon.png`,
    prop: "imageinfo",
    iiprop: "url|mime",
    redirects: "1",
  });

  const response = await fetch(
    `https://www.poe2wiki.net/w/api.php?${params.toString()}`
  );

  if (!response.ok) {
    throw new Error("Could not retrieve Wiki image information.");
  }

  const data = (await response.json()) as WikiImageResponse;

  if (data.error) {
    throw new Error(data.error.info ?? "Wiki image lookup failed.");
  }

  const image = data.query?.pages?.[0]?.imageinfo?.[0];

  if (!image?.url) {
    return null;
  }

  const imageUrl = new URL(image.url);

  if (
    imageUrl.protocol !== "https:" ||
    imageUrl.hostname !== "www.poe2wiki.net" ||
    imageUrl.username ||
    imageUrl.password ||
    imageUrl.port
  ) {
    return null;
  }

  const allowedTypes = [
    "image/png",
    "image/jpeg",
    "image/webp",
  ];

  if (!image.mime || !allowedTypes.includes(image.mime)) {
    return null;
  }

  const imageResponse = await fetch(imageUrl.toString());

  if (!imageResponse.ok) {
    throw new Error("Could not load Wiki image.");
  }

  const buffer = await imageResponse.arrayBuffer();

if (buffer.byteLength > 2 * 1024 * 1024) {
  return null;
}

const bytes = new Uint8Array(buffer);

const isPng =
  bytes[0] === 0x89 &&
  bytes[1] === 0x50 &&
  bytes[2] === 0x4e &&
  bytes[3] === 0x47 &&
  bytes[4] === 0x0d &&
  bytes[5] === 0x0a &&
  bytes[6] === 0x1a &&
  bytes[7] === 0x0a;

const isJpeg =
  bytes[0] === 0xff &&
  bytes[1] === 0xd8 &&
  bytes[2] === 0xff;

const isWebp =
  bytes[0] === 0x52 &&
  bytes[1] === 0x49 &&
  bytes[2] === 0x46 &&
  bytes[3] === 0x46 &&
  bytes[8] === 0x57 &&
  bytes[9] === 0x45 &&
  bytes[10] === 0x42 &&
  bytes[11] === 0x50;

const mimeType = isPng
  ? "image/png"
  : isJpeg
    ? "image/jpeg"
    : isWebp
      ? "image/webp"
      : null;

if (!mimeType) {
  return null;
}

return new Blob([buffer], { type: mimeType });
}