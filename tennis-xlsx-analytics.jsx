import { useState, useRef, useCallback } from "react";
import * as XLSX from "xlsx";

// ── Helpers ────────────────────────────────────────────────────────────────

function sheetsToText(workbook) {
  return workbook.SheetNames.map((name) => {
    const ws = workbook.Sheets[name];
    const csv = XLSX.utils.sheet_to_csv(ws, { skipHidden: true });
    return `=== Sheet: ${name} ===\n${csv}`;
  }).join("\n\n");
}

function sheetsToPreview(workbook) {
  return workbook.SheetNames.map((name) => {
    const ws = workbook.Sheets[name];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
    return { name, rows: rows.slice(0, 8) };
  });
}

// ── Sub-components ─────────────────────────────────────────────────────────

function DropZone({ onFile }) {
  const [dragging, setDragging] = useState(false);
  const inputRef = useRef();

  const handle = (file) => {
    if (!file) return;
    if (!file.name.match(/\.(xlsx|xls)$/i)) {
      alert("Please upload an .xlsx or .xls file.");
      return;
    }
    const reader = new FileReader();
    reader.onload = (e) => {
      const data = new Uint8Array(e.target.result);
      const wb = XLSX.read(data, { type: "array" });
      onFile(file.name, wb);
    };
    reader.readAsArrayBuffer(file);
  };

  const onDrop = useCallback((e) => {
    e.preventDefault();
    setDragging(false);
    handle(e.dataTransfer.files[0]);
  }, []);

  return (
    <div
      onDragOver={(e) => { e.preventDefault(); setDragging(true); }}
      onDragLeave={() => setDragging(false)}
      onDrop={onDrop}
      onClick={() => inputRef.current.click()}
      style={{
        border: `2px dashed ${dragging ? "#c8f53a" : "#2e4020"}`,
        borderRadius: 4,
        padding: "52px 32px",
        textAlign: "center",
        cursor: "pointer",
        background: dragging ? "#c8f53a0d" : "#111a09",
        transition: "all 0.2s",
      }}
    >
      <input
        ref={inputRef}
        type="file"
        accept=".xlsx,.xls"
        style={{ display: "none" }}
        onChange={(e) => handle(e.target.files[0])}
      />
      <div style={{ fontSize: 40, marginBottom: 14 }}>📊</div>
      <div style={{ fontFamily: "'Barlow Condensed',sans-serif", fontWeight: 800, fontSize: 18, letterSpacing: 2, color: "#c8f53a", marginBottom: 8 }}>
        DROP YOUR XLSX HERE
      </div>
      <div style={{ color: "#4a6a30", fontSize: 13 }}>
        or click to browse · .xlsx / .xls accepted
      </div>
    </div>
  );
}

function SheetPreview({ sheets }) {
  const [active, setActive] = useState(0);
  const sheet = sheets[active];
  if (!sheet) return null;
  const cols = sheet.rows[0] || [];

  return (
    <div style={{ background: "#0d1508", border: "1px solid #1e2e12", borderRadius: 4, overflow: "hidden" }}>
      {/* tabs */}
      <div style={{ display: "flex", borderBottom: "1px solid #1e2e12", overflowX: "auto" }}>
        {sheets.map((s, i) => (
          <button key={i} onClick={() => setActive(i)} style={{
            background: active === i ? "#c8f53a" : "transparent",
            color: active === i ? "#0d1508" : "#4a6a30",
            border: "none", padding: "8px 18px", fontSize: 11, cursor: "pointer",
            fontFamily: "'Barlow Condensed',sans-serif", fontWeight: 700, letterSpacing: 1,
            whiteSpace: "nowrap", transition: "all 0.15s",
          }}>{s.name}</button>
        ))}
      </div>
      {/* table */}
      <div style={{ overflowX: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
          <thead>
            <tr>
              {cols.map((c, i) => (
                <th key={i} style={{ padding: "8px 12px", textAlign: "left", color: "#c8f53a", fontFamily: "'Barlow Condensed',sans-serif", letterSpacing: 1, fontWeight: 700, fontSize: 11, borderBottom: "1px solid #1e2e12", whiteSpace: "nowrap" }}>
                  {String(c)}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {sheet.rows.slice(1).map((row, ri) => (
              <tr key={ri} style={{ background: ri % 2 === 0 ? "#0d1508" : "#111a09" }}>
                {cols.map((_, ci) => (
                  <td key={ci} style={{ padding: "7px 12px", color: "#8aaa6a", borderBottom: "1px solid #1a2810", whiteSpace: "nowrap" }}>
                    {String(row[ci] ?? "")}
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
        <div style={{ color: "#3a5a20", fontSize: 11, padding: "8px 12px", borderTop: "1px solid #1e2e12" }}>
          Showing first 7 rows · full data sent to AI
        </div>
      </div>
    </div>
  );
}

function AnalysisSection({ title, icon, content }) {
  const [open, setOpen] = useState(true);
  return (
    <div style={{ border: "1px solid #1e2e12", borderRadius: 4, overflow: "hidden", marginBottom: 2 }}>
      <div onClick={() => setOpen(!open)} style={{
        display: "flex", alignItems: "center", gap: 12, padding: "13px 18px",
        cursor: "pointer", background: open ? "#1a2a0a" : "#0d1508", transition: "all 0.2s",
      }}>
        <span style={{ color: open ? "#c8f53a" : "#4a6a30", fontSize: 15 }}>{icon}</span>
        <span style={{ fontFamily: "'Barlow Condensed',sans-serif", fontWeight: 700, fontSize: 13, letterSpacing: 1.5, textTransform: "uppercase", color: open ? "#c8f53a" : "#6a8a50", flex: 1 }}>
          {title}
        </span>
        <span style={{ color: "#3a5a20", fontSize: 11 }}>{open ? "▲" : "▼"}</span>
      </div>
      {open && content && (
        <div style={{ padding: "16px 20px", background: "#0a1006", borderTop: "1px solid #1e2e12" }}>
          <div style={{ color: "#9aba7a", fontSize: 13.5, lineHeight: 1.85, whiteSpace: "pre-wrap" }}>
            {content}
          </div>
        </div>
      )}
    </div>
  );
}

function RatingPill({ label, value }) {
  const pct = Math.min(value, 100);
  const color = pct >= 65 ? "#c8f53a" : pct >= 40 ? "#f5c842" : "#ff5a5a";
  return (
    <div style={{ background: "#111a09", border: "1px solid #1e2e12", borderRadius: 4, padding: "14px 16px" }}>
      <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 8 }}>
        <span style={{ fontFamily: "'Barlow Condensed',sans-serif", fontWeight: 700, fontSize: 11, letterSpacing: 1, textTransform: "uppercase", color: "#6a8a50" }}>{label.replace(/_/g, " ")}</span>
        <span style={{ color, fontWeight: 800, fontSize: 14 }}>{value}</span>
      </div>
      <div style={{ height: 4, background: "#1e2e12", borderRadius: 2 }}>
        <div style={{ width: `${pct}%`, height: "100%", background: color, borderRadius: 2, transition: "width 1s ease" }} />
      </div>
    </div>
  );
}

// ── Main App ───────────────────────────────────────────────────────────────

export default function App() {
  const [fileName, setFileName] = useState(null);
  const [workbook, setWorkbook]   = useState(null);
  const [preview, setPreview]     = useState(null);
  const [prompt, setPrompt]       = useState("");
  const [analysis, setAnalysis]   = useState(null);
  const [loading, setLoading]     = useState(false);
  const [error, setError]         = useState("");
  const [stage, setStage]         = useState("upload"); // upload | ready | result

  const handleFile = (name, wb) => {
    setFileName(name);
    setWorkbook(wb);
    setPreview(sheetsToPreview(wb));
    setAnalysis(null);
    setError("");
    setStage("ready");
  };

  const runAnalysis = async () => {
    if (!workbook) return;
    setLoading(true);
    setError("");
    setAnalysis(null);

    const rawData = sheetsToText(workbook);
    const userQ = prompt.trim() || "Provide a full tactical analysis of this tennis match data.";

    const systemPrompt = `You are an elite collegiate tennis tactical analyst. A coach has uploaded a match statistics spreadsheet. Analyze the data thoroughly and return ONLY a valid JSON object — no markdown, no backticks, no preamble.

JSON structure:
{
  "match_summary": "2-3 sentence overview of how the match unfolded tactically",
  "key_insight": "The single most important tactical finding in 1 sentence",
  "ratings": {
    "serve_effectiveness": <0-100>,
    "return_game": <0-100>,
    "rally_control": <0-100>,
    "net_aggression": <0-100>,
    "mental_resilience": <0-100>
  },
  "serve_patterns": "Detailed analysis of serve patterns, placement, first vs second serve split, and how the serve constructed points. Reference specific numbers.",
  "shot_selection": "Analysis of shot distribution (forehand/backhand), crosscourt vs DTL tendencies, winner-to-error ratio, and risk management.",
  "rally_tendencies": "Analysis of preferred rally length, court positioning during exchanges, how performance shifts as rallies extend.",
  "pressure_points": "How the player performed on break points, tiebreaks, and pivotal games. Where they elevated or collapsed.",
  "tactical_recommendations": "4 specific, numbered, actionable coaching recommendations based directly on the data.",
  "data_quality_notes": "Any observations about missing data, data quality issues, or caveats in the analysis."
}`;

    const userMessage = `File: ${fileName}\nCoach question: ${userQ}\n\nSpreadsheet data:\n${rawData}`;

    try {
      const res = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model: "claude-sonnet-4-20250514",
          max_tokens: 1000,
          system: systemPrompt,
          messages: [{ role: "user", content: userMessage }],
        }),
      });

      const data = await res.json();
      if (data.error) throw new Error(data.error.message);

      const raw = data.content?.find((b) => b.type === "text")?.text || "";
      const clean = raw.replace(/```json|```/g, "").trim();
      const parsed = JSON.parse(clean);
      setAnalysis(parsed);
      setStage("result");
    } catch (e) {
      setError("Analysis failed: " + e.message);
    }
    setLoading(false);
  };

  const reset = () => {
    setFileName(null); setWorkbook(null); setPreview(null);
    setAnalysis(null); setError(""); setStage("upload"); setPrompt("");
  };

  const SECTIONS = [
    { key: "serve_patterns",         title: "Serve Patterns",       icon: "◈" },
    { key: "shot_selection",         title: "Shot Selection",       icon: "◎" },
    { key: "rally_tendencies",       title: "Rally Tendencies",     icon: "⟳" },
    { key: "pressure_points",        title: "Pressure Points",      icon: "⚡" },
    { key: "tactical_recommendations", title: "Game Plan",          icon: "▣" },
    { key: "data_quality_notes",     title: "Data Notes",           icon: "ℹ" },
  ];

  return (
    <div style={{ minHeight: "100vh", background: "#080e04", fontFamily: "'DM Sans',sans-serif", color: "#c8d8b0" }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Barlow+Condensed:wght@600;700;800&family=DM+Sans:wght@400;500;600&display=swap');
        * { box-sizing: border-box; margin: 0; padding: 0; }
        ::-webkit-scrollbar { width: 4px; height: 4px; }
        ::-webkit-scrollbar-track { background: #080e04; }
        ::-webkit-scrollbar-thumb { background: #2e4020; border-radius: 2px; }
        @keyframes spin { to { transform: rotate(360deg); } }
        @keyframes fadeUp { from { opacity:0; transform:translateY(10px); } to { opacity:1; transform:translateY(0); } }
        .fade-up { animation: fadeUp 0.4s ease forwards; }
      `}</style>

      {/* Header */}
      <div style={{ borderBottom: "2px solid #c8f53a", background: "#080e04", padding: "0 28px" }}>
        <div style={{ maxWidth: 900, margin: "0 auto", display: "flex", alignItems: "center", justifyContent: "space-between", height: 58 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
            <div style={{ background: "#c8f53a", width: 34, height: 34, borderRadius: 3, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 17 }}>🎾</div>
            <div>
              <div style={{ fontFamily: "'Barlow Condensed',sans-serif", fontWeight: 800, fontSize: 19, color: "#c8f53a", letterSpacing: 2 }}>COURTIQ</div>
              <div style={{ color: "#3a6020", fontSize: 9, letterSpacing: 3, fontWeight: 600 }}>XLSX TACTICAL ANALYTICS</div>
            </div>
          </div>
          {stage !== "upload" && (
            <button onClick={reset} style={{ background: "none", border: "1px solid #2e4020", color: "#6a8a50", borderRadius: 3, padding: "6px 14px", fontSize: 11, cursor: "pointer", fontFamily: "'Barlow Condensed',sans-serif", fontWeight: 700, letterSpacing: 1 }}>
              ← NEW FILE
            </button>
          )}
        </div>
      </div>

      <div style={{ maxWidth: 900, margin: "0 auto", padding: "32px 28px" }}>

        {/* ── UPLOAD ── */}
        {stage === "upload" && (
          <div className="fade-up">
            <div style={{ marginBottom: 28 }}>
              <div style={{ fontFamily: "'Barlow Condensed',sans-serif", fontWeight: 800, fontSize: 38, color: "#c8f53a", letterSpacing: 1, lineHeight: 1 }}>
                UPLOAD MATCH DATA
              </div>
              <div style={{ color: "#4a6a30", fontSize: 14, marginTop: 10, maxWidth: 520 }}>
                Upload an Excel spreadsheet containing tennis match statistics. Claude will extract and analyze every tactical pattern in the data.
              </div>
            </div>
            <DropZone onFile={handleFile} />
            <div style={{ marginTop: 20, background: "#0d1508", border: "1px solid #1e2e12", borderRadius: 4, padding: 18 }}>
              <div style={{ fontFamily: "'Barlow Condensed',sans-serif", fontWeight: 700, fontSize: 10, letterSpacing: 2, color: "#3a5a20", marginBottom: 12 }}>WHAT THE AI ANALYZES</div>
              <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 10 }}>
                {[["◈","Serve patterns & placement"],["◎","Shot selection & distribution"],["⟳","Rally length tendencies"],["⚡","Pressure point performance"],["▣","Tactical game-plan recs"],["ℹ","Data quality & gaps"]].map(([icon, label]) => (
                  <div key={label} style={{ display: "flex", alignItems: "center", gap: 8 }}>
                    <span style={{ color: "#c8f53a", fontSize: 13 }}>{icon}</span>
                    <span style={{ color: "#6a8a50", fontSize: 12 }}>{label}</span>
                  </div>
                ))}
              </div>
            </div>
          </div>
        )}

        {/* ── READY ── */}
        {stage === "ready" && preview && (
          <div className="fade-up">
            {/* File badge */}
            <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 22 }}>
              <div style={{ background: "#c8f53a", borderRadius: 3, padding: "4px 10px", fontFamily: "'Barlow Condensed',sans-serif", fontWeight: 800, fontSize: 12, color: "#080e04", letterSpacing: 1 }}>
                XLSX LOADED
              </div>
              <div style={{ color: "#6a8a50", fontSize: 13 }}>{fileName}</div>
              <div style={{ color: "#3a5a20", fontSize: 12 }}>· {workbook.SheetNames.length} sheet{workbook.SheetNames.length !== 1 ? "s" : ""}</div>
            </div>

            {/* Preview */}
            <div style={{ marginBottom: 20 }}>
              <div style={{ fontFamily: "'Barlow Condensed',sans-serif", fontWeight: 700, fontSize: 10, letterSpacing: 2, color: "#3a5a20", marginBottom: 8 }}>DATA PREVIEW</div>
              <SheetPreview sheets={preview} />
            </div>

            {/* Optional prompt */}
            <div style={{ marginBottom: 18 }}>
              <div style={{ fontFamily: "'Barlow Condensed',sans-serif", fontWeight: 700, fontSize: 10, letterSpacing: 2, color: "#3a5a20", marginBottom: 8 }}>
                COACHING QUESTION <span style={{ color: "#2e4020", fontWeight: 400 }}>(optional)</span>
              </div>
              <input
                value={prompt}
                onChange={(e) => setPrompt(e.target.value)}
                placeholder="e.g. Why did we lose the second set? Focus on break point performance."
                style={{
                  width: "100%", background: "#0d1508", border: "1px solid #2e4020", borderRadius: 4,
                  padding: "11px 14px", fontSize: 13, color: "#c8d8b0",
                  fontFamily: "'DM Sans',sans-serif",
                }}
              />
            </div>

            {error && (
              <div style={{ color: "#ff5a5a", background: "#1a0808", border: "1px solid #3a1010", borderRadius: 4, padding: "10px 14px", marginBottom: 14, fontSize: 13 }}>
                {error}
              </div>
            )}

            <button onClick={runAnalysis} disabled={loading} style={{
              width: "100%", background: loading ? "#4a6a30" : "#c8f53a", border: "none", borderRadius: 4,
              padding: "16px", fontFamily: "'Barlow Condensed',sans-serif", fontWeight: 800, fontSize: 16,
              letterSpacing: 2, color: "#080e04", cursor: loading ? "not-allowed" : "pointer", transition: "all 0.2s",
              display: "flex", alignItems: "center", justifyContent: "center", gap: 12,
            }}>
              {loading ? (
                <>
                  <div style={{ width: 16, height: 16, border: "2px solid #080e04", borderTopColor: "transparent", borderRadius: "50%", animation: "spin 0.8s linear infinite" }} />
                  ANALYZING TACTICAL PATTERNS...
                </>
              ) : "▣ RUN AI TACTICAL ANALYSIS"}
            </button>
          </div>
        )}

        {/* ── RESULT ── */}
        {stage === "result" && analysis && (
          <div className="fade-up">
            {/* Verdict banner */}
            <div style={{ background: "#0d1a06", border: "1px solid #2e4020", borderLeft: "4px solid #c8f53a", borderRadius: 4, padding: 22, marginBottom: 20 }}>
              <div style={{ fontFamily: "'Barlow Condensed',sans-serif", fontWeight: 700, fontSize: 10, letterSpacing: 2, color: "#4a7a30", marginBottom: 8 }}>MATCH VERDICT · {fileName}</div>
              <div style={{ color: "#d8f0b0", fontSize: 15, lineHeight: 1.75, marginBottom: 12 }}>{analysis.match_summary}</div>
              {analysis.key_insight && (
                <div style={{ display: "flex", gap: 10, alignItems: "flex-start", paddingTop: 12, borderTop: "1px solid #1e2e12" }}>
                  <span style={{ color: "#c8f53a", fontSize: 15, flexShrink: 0 }}>⚡</span>
                  <span style={{ color: "#c8f53a", fontSize: 13, fontWeight: 600, lineHeight: 1.6 }}>{analysis.key_insight}</span>
                </div>
              )}
            </div>

            {/* Ratings grid */}
            {analysis.ratings && (
              <div style={{ marginBottom: 20 }}>
                <div style={{ fontFamily: "'Barlow Condensed',sans-serif", fontWeight: 700, fontSize: 10, letterSpacing: 2, color: "#3a5a20", marginBottom: 10 }}>TACTICAL RATINGS</div>
                <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 10 }}>
                  {Object.entries(analysis.ratings).map(([k, v]) => (
                    <RatingPill key={k} label={k} value={v} />
                  ))}
                </div>
              </div>
            )}

            {/* Accordion sections */}
            <div style={{ marginBottom: 20 }}>
              {SECTIONS.map((s) =>
                analysis[s.key] ? (
                  <AnalysisSection key={s.key} title={s.title} icon={s.icon} content={analysis[s.key]} />
                ) : null
              )}
            </div>

            {/* Actions */}
            <div style={{ display: "flex", gap: 10 }}>
              <button onClick={() => { setStage("ready"); setAnalysis(null); }} style={{
                flex: 1, background: "#c8f53a", border: "none", borderRadius: 4, padding: "14px",
                fontFamily: "'Barlow Condensed',sans-serif", fontWeight: 800, fontSize: 14,
                letterSpacing: 2, color: "#080e04", cursor: "pointer",
              }}>◈ RE-ANALYZE</button>
              <button onClick={reset} style={{
                background: "none", border: "1px solid #2e4020", borderRadius: 4, padding: "14px 20px",
                fontFamily: "'Barlow Condensed',sans-serif", fontWeight: 700, fontSize: 12,
                letterSpacing: 1, color: "#6a8a50", cursor: "pointer",
              }}>⊡ NEW FILE</button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
