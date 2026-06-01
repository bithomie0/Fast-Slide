"use client";
import { useState } from "react";

export default function Home() {
  const [topic, setTopic] = useState("");
  const [notes, setNotes] = useState("");
  const [includeAgenda, setIncludeAgenda] = useState(true);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");

  async function generate() {
    setBusy(true);
    setError("");
    try {
      const res = await fetch("/api/generate", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ topic, notes, includeAgenda }),
      });
      if (!res.ok) {
        setError(await res.text());
        return;
      }
      const blob = await res.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "presentation.pptx";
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
      <h1 style={{ fontSize: 26, marginBottom: 6 }}>Siemens Energy deck generator</h1>
      <p style={{ color: "#54646E", marginTop: 0 }}>Type a topic, add any notes, and get an on-brand presentation.</p>

      <label style={{ display: "block", fontWeight: "bold", marginTop: 20 }}>Topic</label>
      <input
        value={topic}
        onChange={(e) => setTopic(e.target.value)}
        placeholder="e.g. Why Siemens Energy wins the AI data-center power wave"
        style={{ width: "100%", padding: 10, fontSize: 15, marginTop: 6, boxSizing: "border-box" }}
      />

      <label style={{ display: "block", fontWeight: "bold", marginTop: 16 }}>Notes (optional)</label>
      <textarea
        value={notes}
        onChange={(e) => setNotes(e.target.value)}
        placeholder="Any specific points, data, or audience details to include"
        rows={5}
        style={{ width: "100%", padding: 10, fontSize: 15, marginTop: 6, boxSizing: "border-box" }}
      />

      <label style={{ display: "flex", alignItems: "center", gap: 8, marginTop: 16, fontSize: 15 }}>
        <input type="checkbox" checked={includeAgenda} onChange={(e) => setIncludeAgenda(e.target.checked)} />
        Include a table of contents (agenda)
      </label>

      <button
        onClick={generate}
        disabled={busy}
        style={{ marginTop: 20, padding: "12px 22px", fontSize: 16, background: busy ? "#7B919D" : "#4D217A", color: "#fff", border: "none", borderRadius: 6, cursor: busy ? "default" : "pointer" }}
      >
        {busy ? "Generating…" : "Generate deck"}
      </button>

      {error && (
        <pre style={{ marginTop: 18, padding: 12, background: "#FBEAEA", color: "#8a1f1f", whiteSpace: "pre-wrap", borderRadius: 6 }}>{error}</pre>
      )}
    </main>
  );
}
