"use client";
import { useState } from "react";

export default function Rebrand() {
  const [file, setFile] = useState<File | null>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");

  async function rebrand() {
    if (!file) { setError("Choose a PDF first."); return; }
    setBusy(true);
    setError("");
    try {
      const fd = new FormData();
      fd.append("pdf", file);
      const res = await fetch("/api/rebrand", { method: "POST", body: fd });
      if (!res.ok) { setError(await res.text()); return; }
      const blob = await res.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "rebranded.pptx";
      a.click();
      URL.revokeObjectURL(url);
    } catch (e: any) {
      setError(e?.message ?? String(e));
    } finally {
      setBusy(false);
    }
  }

  return (
    <main style={{ maxWidth: 680, margin: "60px auto", padding: 24, fontFamily: "Arial, sans-serif", color: "#1B1534" }}>
      <h1 style={{ fontSize: 26, marginBottom: 6 }}>Rebrand a deck</h1>
      <p style={{ color: "#54646E", marginTop: 0 }}>
        Export your NotebookLM deck as a <b>PDF</b>, upload it here, and get it rebuilt in the Siemens Energy
        template — on-brand and with real, editable text.
      </p>

      <div style={{ marginTop: 20, padding: 20, border: "2px dashed #C9BEDD", borderRadius: 8 }}>
        <input type="file" accept="application/pdf" onChange={(e) => setFile(e.target.files?.[0] ?? null)} />
        {file && <div style={{ marginTop: 10, color: "#4D217A" }}>Selected: {file.name}</div>}
      </div>

      <button
        onClick={rebrand}
        disabled={busy}
        style={{ marginTop: 20, padding: "12px 22px", fontSize: 16, background: busy ? "#7B919D" : "#4D217A", color: "#fff", border: "none", borderRadius: 6, cursor: busy ? "default" : "pointer" }}
      >
        {busy ? "Rebranding…" : "Rebrand deck"}
      </button>

      <p style={{ marginTop: 16, fontSize: 13, color: "#54646E" }}>
        Tip: reading a PDF takes a little longer than generating from scratch, and exact figures should be
        spot-checked after — vision can occasionally misread a number off a slide image.
      </p>

      {error && (
        <pre style={{ marginTop: 18, padding: 12, background: "#FBEAEA", color: "#8a1f1f", whiteSpace: "pre-wrap", borderRadius: 6 }}>{error}</pre>
      )}
    </main>
  );
}
