import { useEffect, useState } from "react";
import { fetchUniqueImage } from "./wikiUniqueImage";
import { fetchUniqueAcquisition } from "./wikiUniqueAcquisition";
import { openUrl } from "@tauri-apps/plugin-opener";
import UniquePricePanel from "./UniquePricePanel";

type UniqueDetailsProps = {
  unique: {
    id: string;
    name: string;
    baseType: string | null;
    itemType: string;
    variantLabel: string | null;
    isLegacyOnly?: boolean;
  };
  collectionName: string;
  collectionStatus: string;
  onBack: () => void;
};

export default function UniqueDetails({
  unique,
  collectionName,
  collectionStatus,
  onBack,
}: UniqueDetailsProps) {
  const [wikiError, setWikiError] = useState("");

  const [acquisitionLines, setAcquisitionLines] = useState<string[]>([]);
const [acquisitionLoading, setAcquisitionLoading] = useState(true);
const [acquisitionError, setAcquisitionError] = useState(false);

useEffect(() => {
  let cancelled = false;

  setAcquisitionLines([]);
  setAcquisitionLoading(true);
  setAcquisitionError(false);

  async function loadAcquisition() {
    try {
      const lines = await fetchUniqueAcquisition(
        unique.id,
        unique.name
      );

      if (!cancelled) {
        setAcquisitionLines(lines);
      }
    } catch {
      if (!cancelled) {
        setAcquisitionError(true);
      }
    } finally {
      if (!cancelled) {
        setAcquisitionLoading(false);
      }
    }
  }

  void loadAcquisition();

  return () => {
    cancelled = true;
  };
}, [unique.id, unique.name]);

  const [imageUrl, setImageUrl] = useState<string | null>(null);
const [imageLoading, setImageLoading] = useState(true);
const [imageError, setImageError] = useState(false);

useEffect(() => {
  let cancelled = false;
  let objectUrl: string | null = null;

  setImageUrl(null);
  setImageLoading(true);
  setImageError(false);

  async function loadImage() {
    try {
      const image = await fetchUniqueImage(unique.name);

      if (!cancelled && image) {
        objectUrl = URL.createObjectURL(image);
        setImageUrl(objectUrl);
      }
    } catch {
      if (!cancelled) {
        setImageError(true);
      }
    } finally {
      if (!cancelled) {
        setImageLoading(false);
      }
    }
  }

  void loadImage();

  return () => {
    cancelled = true;

    if (objectUrl) {
      URL.revokeObjectURL(objectUrl);
    }
  };
}, [unique.name]);

  async function openWikiPage() {
    try {
      setWikiError("");

      const pageId =
        /^poewiki:(\d+):/.exec(unique.id)?.[1];

      const url = pageId
        ? `https://www.poe2wiki.net/w/index.php?curid=${pageId}`
        : `https://www.poe2wiki.net/w/index.php?search=${encodeURIComponent(unique.name)}`;

      await openUrl(url);
    } catch (error) {
      setWikiError(
        error instanceof Error
          ? error.message
          : String(error),
      );
    }
  }

  return (
    <section className="unique-details-page">
      <button
        type="button"
        className="settings-button"
        onClick={onBack}
      >
        ← Back to Collection
      </button>

      <div className="unique-details-card">
      <div className="unique-details-image">
  {imageLoading ? (
    <span>Loading image...</span>
  ) : imageUrl ? (
    <img
      src={imageUrl}
      alt={unique.name}
    />
  ) : (
    <span>
      {imageError
        ? "Could not load Wiki image"
        : "No Wiki image available"}
    </span>
  )}
</div>
        <h2>{unique.name}</h2>

        {unique.baseType && (
          <p className="unique-details-base">
            {unique.baseType}
          </p>
        )}

        {unique.variantLabel && (
          <p className="unique-details-base">
            {unique.variantLabel}
          </p>
        )}

        <div className="unique-details-info">
          <div>
            <span>Item Type</span>
            <strong>{unique.itemType}</strong>
          </div>

          <div>
            <span>Collection</span>
            <strong>{collectionName}</strong>
          </div>

          <div>
            <span>Collection Status</span>
            <strong>{collectionStatus}</strong>
          </div>
        </div>

        <div className="unique-details-bottom">
          <div className="unique-details-section">
            <h3>How to obtain</h3>

          {acquisitionLoading ? (
  <p>Loading acquisition information...</p>
) : acquisitionError ? (
  <p>Could not load acquisition information from the Wiki.</p>
) : acquisitionLines.length > 0 ? (
  <>
    {acquisitionLines.map((line, index) => (
      <p key={index}>{line}</p>
    ))}

    <p className="unique-details-source">
      Source: PoE 2 Wiki. Information reflects the current Wiki
      and may differ for older leagues or legacy variants.
    </p>
  </>
) : (
  <p>No acquisition information is currently available.</p>
)}

          <button
            type="button"
            className="settings-button"
            onClick={() => void openWikiPage()}
          >
            Open Current Wiki Page
          </button>

          {wikiError && (
            <p className="error-message">
              {wikiError}
            </p>
          )}
        </div>

        <UniquePricePanel
          unique={unique}
          collectionName={collectionName}
        />

        </div>
      </div>
    </section>
  );
}