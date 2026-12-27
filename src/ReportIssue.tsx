import { useState } from "react";
import { openUrl } from "@tauri-apps/plugin-opener";
import { SUPPORT_EMAIL } from "./supportLinks";

type ReportType = "bug" | "unique";

export default function ReportIssue({
  version,
}: {
  version: string;
}) {
  const [reportType, setReportType] =
    useState<ReportType>("bug");

  const [error, setError] = useState("");
  const [showTemplate, setShowTemplate] = useState(false);

  const subject =
    reportType === "bug"
      ? "[PoE 2 Tracker] Bug Report"
      : "[PoE 2 Tracker] Unique Report";

  const body =
    reportType === "bug"
      ? [
          `Tracker version: ${version || "Unknown"}`,
          "",
          "Description of the bug:",
          "",
          "Steps to reproduce:",
          "",
          "Expected behaviour:",
          "",
          "Actual behaviour:",
          "",
          "Please attach screenshots if relevant.",
        ].join("\r\n")
      : [
          `Tracker version: ${version || "Unknown"}`,
          "",
          "Unique name:",
          "",
          "Base item type:",
          "",
          "League:",
          "",
          "What is incorrect or missing?",
          "",
          "Correct information (if known):",
          "",
          "Please attach screenshots or Wiki links if relevant.",
        ].join("\r\n");

  async function openReport(
    method: "default" | "gmail"
  ) {
    setError("");

    const url =
      method === "gmail"
        ? `https://mail.google.com/mail/?view=cm&fs=1&to=${encodeURIComponent(SUPPORT_EMAIL)}&su=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`
        : `mailto:${SUPPORT_EMAIL}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`;

    try {
      await openUrl(url);
    } catch {
      setError(
        "Could not open your email application. Please use the email address above and the template below."
      );

      setShowTemplate(true);
    }
  }

  return (
    <div className="settings-section settings-divider-section">
      <h3>Report an Issue</h3>

      <div style={{ display: "grid", gap: 8 }}>
        <select
          className="collection-profile-select"
          value={reportType}
          onChange={(event) => {
            setReportType(
              event.target.value === "unique"
                ? "unique"
                : "bug"
            );
            setError("");
          }}
        >
          <option value="bug">Report a Bug</option>
          <option value="unique">Report a Unique</option>
        </select>

        <p className="settings-help">
          {reportType === "bug"
            ? "Report unexpected tracker behaviour, errors or broken features."
            : "Report missing uniques, incorrect variants or identification problems."}
        </p>

        <button
          type="button"
          className="reset-settings-button"
          onClick={() => void openReport("default")}
        >
          Open Email App
        </button>

        <button
          type="button"
          className="reset-settings-button"
          onClick={() => void openReport("gmail")}
        >
          Open in Gmail
        </button>

        <button
          type="button"
          className="reset-settings-button"
          onClick={() =>
            setShowTemplate((current) => !current)
          }
        >
          {showTemplate
            ? "Hide Email Template"
            : "Show Email Template"}
        </button>

        <p
          className="settings-help"
          style={{ userSelect: "text" }}
        >
          {SUPPORT_EMAIL}
        </p>

        {error && (
          <p className="error-message">{error}</p>
        )}

        {showTemplate && (
          <>
            <label>Subject</label>¨¨

            <input
              className="collection-profile-select"
              type="text"
              readOnly
              value={subject}
              onFocus={(event) =>
                event.currentTarget.select()
              }
            />

            <label>Message</label>

            <textarea
              className="parser-test-textarea"
              readOnly
              value={body}
              rows={8}
              onFocus={(event) =>
                event.currentTarget.select()
              }
            />
          </>
        )}
      </div>
    </div>
  );
}