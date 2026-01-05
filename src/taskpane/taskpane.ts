import { redactDocumentEverywhere } from "../utils/redaction";

function byId<T extends HTMLElement>(id: string): T {
  const el = document.getElementById(id);
  if (!el) throw new Error(`Missing element: ${id}`);
  return el as T;
}

const statusEl = () => byId<HTMLDivElement>("status");
const redactBtn = () => byId<HTMLButtonElement>("redactBtn");
const clearStatusBtn = () => byId<HTMLButtonElement>("clearStatusBtn");

function setStatus(msg: string, kind: "ok" | "err" | "info" = "info") {
  const el = statusEl();
  el.classList.remove("ok", "err");
  if (kind === "ok") el.classList.add("ok");
  if (kind === "err") el.classList.add("err");
  el.textContent = msg;
}

Office.onReady(() => {
  setStatus("Ready. Open a document and click “Redact Sensitive Information”.", "info");

  redactBtn().addEventListener("click", async () => {
    redactBtn().disabled = true;
    setStatus("Processing…", "info");

    try {
      const result = await redactDocumentEverywhere();
      const parts: string[] = [];

      parts.push(result.trackingEnabled ? "Track Changes: enabled." : "Track Changes: not supported here (skipped).");
      parts.push(result.headerInserted ? "Header: inserted." : "Header: already present (kept).");
      parts.push(`Redactions: ${result.redactionsApplied} occurrence(s) replaced.`);
      parts.push(`Tagged controls: ${result.controlsTagged} content control(s) tagged REDACT.`);

      setStatus(parts.join(" "), "ok");
    } catch (e: unknown) {
      const msg = e instanceof Error ? e.message : String(e);
      setStatus(`Failed: ${msg}`, "err");
      console.error(e);
    } finally {
      redactBtn().disabled = false;
    }
  });

  clearStatusBtn().addEventListener("click", () => {
    setStatus("Ready.", "info");
  });
});
