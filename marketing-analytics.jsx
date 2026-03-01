import { useState, useRef, useCallback } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";

const SYSTEM_PROMPT = `You are NEXUS, an elite Marketing Analytics engine modeled after Enginius (DecisionPro). You perform rigorous, business-focused quantitative analysis.

CORE CAPABILITIES:
1. CONJOINT ANALYSIS
   - Compute part-worth utilities via OLS regression on dummy-coded attribute levels
   - Attribute importance = (max partworth - min partworth) / sum of all ranges × 100%
   - Rank attributes by importance

2. LOGIT / CHOICE MODELS
   - Multinomial logit: P(i) = exp(V_i) / Σ exp(V_j)
   - Binary logit: P = 1 / (1 + exp(-z))
   - Log-likelihood, pseudo R², coefficient interpretation

3. MARKET SHARE SIMULATION
   - BTL rule, First Choice rule, Share of Preference

4. SEGMENTATION, CLV, AD PERFORMANCE ANALYTICS

DATA FORMATS:
- Conjoint: respondent_id, profile_id, rating, attr1, attr2...
- Logit: choice(0/1), X1, X2, X3...
- Ad: campaign, impressions, clicks, conversions, spend

OUTPUT: Show formulas, computed values, markdown tables, plain-language interpretation, and 2-3 strategic recommendations.`;

const MODEL_TAGS = [
  { label: "Conjoint", color: "#f59e0b" },
  { label: "Logit", color: "#10b981" },
  { label: "Market Share", color: "#6366f1" },
  { label: "Ad Analytics", color: "#ef4444" },
  { label: "CLV", color: "#ec4899" },
  { label: "Segmentation", color: "#14b8a6" },
];

// ── Paste your Groq API key here OR enter it in the UI at runtime ──────────────
const HARDCODED_KEY = ""; // e.g. "gsk_xxxxxxxxxxxx"

const SAMPLE_CSV = `respondent_id,profile_id,rating,price,brand,warranty,design
1,1,6,low,A,2yr,modern
1,2,3,high,B,1yr,classic
1,3,7,low,A,3yr,modern
1,4,4,medium,C,2yr,classic
2,1,5,low,B,2yr,classic
2,2,7,medium,A,3yr,modern
2,3,2,high,C,1yr,classic
2,4,6,low,A,2yr,modern
3,1,4,medium,C,2yr,classic
3,2,6,low,A,3yr,modern
3,3,3,high,B,1yr,classic
3,4,7,low,A,2yr,modern`;

function Dots() {
  return (
    <div style={{ display: "flex", gap: 5, padding: "2px 0" }}>
      {[0,1,2].map(i => (
        <div key={i} style={{ width: 7, height: 7, borderRadius: "50%", background: "#f59e0b", animation: `pdot 1.3s ease ${i*0.2}s infinite` }} />
      ))}
    </div>
  );
}

function DataPreview({ data, name }) {
  if (!data?.length) return null;
  const cols = Object.keys(data[0]);
  return (
    <div style={{ background: "rgba(245,158,11,0.07)", border: "1px solid rgba(245,158,11,0.25)", borderRadius: 8, overflow: "hidden", marginBottom: 10 }}>
      <div style={{ padding: "6px 12px", borderBottom: "1px solid rgba(245,158,11,0.15)", fontSize: 11, color: "#f59e0b", display: "flex", gap: 10, fontFamily: "monospace" }}>
        <span>✓ {name}</span>
        <span style={{ color: "rgba(255,255,255,0.35)" }}>{data.length} rows · {cols.length} cols</span>
      </div>
      <div style={{ overflowX: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11 }}>
          <thead>
            <tr>{cols.map(c => <th key={c} style={{ padding: "5px 10px", textAlign: "left", color: "rgba(255,255,255,0.4)", fontWeight: 400, borderBottom: "1px solid rgba(255,255,255,0.05)", whiteSpace: "nowrap", fontFamily: "monospace" }}>{c}</th>)}</tr>
          </thead>
          <tbody>
            {data.slice(0, 4).map((row, i) => (
              <tr key={i} style={{ background: i % 2 ? "rgba(255,255,255,0.015)" : "transparent" }}>
                {cols.map(c => <td key={c} style={{ padding: "4px 10px", color: "rgba(255,255,255,0.65)", fontFamily: "monospace", whiteSpace: "nowrap" }}>{String(row[c])}</td>)}
              </tr>
            ))}
          </tbody>
        </table>
        {data.length > 4 && <div style={{ padding: "4px 10px", fontSize: 10, color: "rgba(255,255,255,0.25)", fontFamily: "monospace" }}>…{data.length - 4} more rows</div>}
      </div>
    </div>
  );
}

function Msg({ m }) {
  const isUser = m.role === "user";
  return (
    <div style={{ display: "flex", gap: 10, justifyContent: isUser ? "flex-end" : "flex-start", marginBottom: 18, animation: "fadeUp .25s ease" }}>
      {!isUser && <div style={{ width: 34, height: 34, borderRadius: 9, flexShrink: 0, background: "linear-gradient(135deg,#f59e0b,#ef4444)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 12, fontWeight: 700, color: "#000", marginTop: 2, fontFamily: "monospace" }}>NX</div>}
      <div style={{ maxWidth: isUser ? "68%" : "80%", background: isUser ? "linear-gradient(135deg,#1d4ed8,#1e40af)" : "rgba(255,255,255,0.04)", border: isUser ? "none" : "1px solid rgba(255,255,255,0.08)", borderRadius: isUser ? "16px 16px 4px 16px" : "4px 16px 16px 16px", padding: "11px 15px", color: "#e2e8f0", fontSize: 13.5, lineHeight: 1.7, whiteSpace: "pre-wrap", fontFamily: isUser ? "monospace" : "Georgia, serif", wordBreak: "break-word" }}>
        {m.preview && <DataPreview data={m.preview} name={m.fileName} />}
        {m.content}
      </div>
      {isUser && <div style={{ width: 34, height: 34, borderRadius: 9, flexShrink: 0, background: "rgba(255,255,255,0.07)", border: "1px solid rgba(255,255,255,0.12)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 15, marginTop: 2 }}>👤</div>}
    </div>
  );
}

export default function Nexus() {
  const [msgs, setMsgs] = useState([]);
  const [input, setInput] = useState("");
  const [busy, setBusy] = useState(false);
  const [fileBusy, setFileBusy] = useState(false);
  const [fileErr, setFileErr] = useState(null);
  const [data, setData] = useState(null);
  const [dataName, setDataName] = useState("");
  const [drag, setDrag] = useState(false);
  const [tab, setTab] = useState("data");
  const [apiErr, setApiErr] = useState(null);
  const [apiKey, setApiKey] = useState(HARDCODED_KEY);
  const fileRef = useRef();
  const bottomRef = useRef();

  const scroll = () => setTimeout(() => bottomRef.current?.scrollIntoView({ behavior: "smooth" }), 60);

  // ── Parse any file ────────────────────────────────────────────────────────
  const processFile = useCallback((file) => {
    if (!file) return;
    setFileErr(null);
    setFileBusy(true);

    const ext = file.name.split(".").pop().toLowerCase();

    const finishXLSX = (arrayBuffer) => {
      try {
        const wb = XLSX.read(new Uint8Array(arrayBuffer), { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
        if (!rows.length) { setFileErr("Spreadsheet appears empty."); setFileBusy(false); return; }
        setData(rows); setDataName(file.name); setTab("chat");
      } catch (e) {
        setFileErr("Excel read error: " + (e.message || "unknown"));
      } finally {
        setFileBusy(false);
      }
    };

    const finishCSV = (text) => {
      try {
        const r = Papa.parse(text, { header: true, skipEmptyLines: true, delimitersToGuess: [",", ";", "|", "\t"] });
        if (!r.data?.length) { setFileErr("File appears empty."); setFileBusy(false); return; }
        setData(r.data); setDataName(file.name); setTab("chat");
      } catch (e) {
        setFileErr("Parse error: " + (e.message || "unknown"));
      } finally {
        setFileBusy(false);
      }
    };

    const reader = new FileReader();
    reader.onerror = () => { setFileErr("Could not read file."); setFileBusy(false); };

    if (["xlsx", "xls", "xlsm", "ods"].includes(ext)) {
      reader.onload = (e) => finishXLSX(e.target.result);
      reader.readAsArrayBuffer(file);
    } else {
      // CSV / TSV / TXT — read as text
      reader.onload = (e) => finishCSV(e.target.result);
      reader.readAsText(file);
    }
  }, []);

  const onDrop = (e) => { e.preventDefault(); setDrag(false); processFile(e.dataTransfer.files[0]); };
  const onFileInput = (e) => { processFile(e.target.files[0]); e.target.value = ""; };

  // ── Send message ──────────────────────────────────────────────────────────
  const send = async (text) => {
    const txt = (text || input).trim();
    if ((!txt && !data) || busy) return;
    setApiErr(null);

    const isFirst = data && msgs.length === 0;
    let apiContent = txt;
    let preview = null;
    let fileName = null;

    if (isFirst) {
      const csvStr = Papa.unparse(data).slice(0, 8000);
      apiContent = `Uploaded file: "${dataName}" (${data.length} rows)\n\nData:\n\`\`\`\n${csvStr}\n\`\`\`\n\n${txt || "Identify the analysis type, validate structure, then run a full report with utilities, logit scores, and strategic recommendations."}`;
      preview = data;
      fileName = dataName;
    } else if (data && txt) {
      const snip = Papa.unparse(data).slice(0, 3000);
      apiContent = `[File: "${dataName}", ${data.length} rows — excerpt]\n${snip}\n\n---\n${txt}`;
    }

    const displayMsg = { role: "user", content: txt || `Analyze: ${dataName}`, preview, fileName };
    const newMsgs = [...msgs, displayMsg];
    setMsgs(newMsgs);
    setInput("");
    setBusy(true);
    scroll();

    const apiHistory = msgs.map(m => ({ role: m.role, content: m.content }));
    apiHistory.push({ role: "user", content: apiContent });

    try {
      const res = await fetch("https://api.groq.com/openai/v1/chat/completions", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Authorization": `Bearer ${apiKey}`,
        },
        body: JSON.stringify({
          model: "llama-3.3-70b-versatile",
          max_tokens: 1000,
          messages: [{ role: "system", content: SYSTEM_PROMPT }, ...apiHistory],
        }),
      });
      const json = await res.json();
      if (json.error) throw new Error(json.error.message || JSON.stringify(json.error));
      const reply = json.choices?.[0]?.message?.content || "No response.";
      setMsgs([...newMsgs, { role: "assistant", content: reply }]);
    } catch (e) {
      setApiErr("API error: " + (e.message || "connection failed"));
    } finally {
      setBusy(false);
      scroll();
    }
  };

  const onKey = (e) => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); send(); } };

  const dlSample = () => {
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([SAMPLE_CSV], { type: "text/csv" }));
    a.download = "sample_conjoint.csv"; a.click();
  };

  // ── Render ────────────────────────────────────────────────────────────────
  return (
    <div style={{ minHeight: "100vh", background: "#090c17", color: "#e2e8f0", display: "flex", flexDirection: "column", fontFamily: "monospace" }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Space+Mono:wght@400;700&display=swap');
        *{box-sizing:border-box;margin:0;padding:0}
        @keyframes pdot{0%,80%,100%{transform:scale(1)}40%{transform:scale(1.5);opacity:.5}}
        @keyframes fadeUp{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:translateY(0)}}
        ::-webkit-scrollbar{width:4px;height:4px}
        ::-webkit-scrollbar-thumb{background:rgba(245,158,11,.2);border-radius:4px}
        textarea{resize:none;background:transparent;border:none;color:#e2e8f0;font-family:monospace;font-size:13px;line-height:1.6;width:100%;outline:none}
        textarea::placeholder{color:rgba(255,255,255,.22)}
        button{cursor:pointer;border:none;font-family:monospace}
      `}</style>

      {/* HEADER */}
      <div style={{ borderBottom: "1px solid rgba(255,255,255,.06)", padding: "0 18px", display: "flex", alignItems: "center", gap: 12, background: "rgba(0,0,0,.3)", minHeight: 54 }}>
        <div style={{ width: 34, height: 34, borderRadius: 8, background: "linear-gradient(135deg,#f59e0b,#ef4444)", display: "flex", alignItems: "center", justifyContent: "center", fontWeight: 700, fontSize: 12, color: "#000" }}>NX</div>
        <div>
          <div style={{ fontWeight: 700, fontSize: 14, letterSpacing: "-.3px" }}>MARKETING ANALYTICS</div>
          <div style={{ fontSize: 9, color: "rgba(255,255,255,.3)", letterSpacing: ".1em" }}>POWERED BY GROQ</div>
        </div>
        <div style={{ display: "flex", gap: 6, marginLeft: 12, flexWrap: "wrap" }}>
          {MODEL_TAGS.map(t => <div key={t.label} style={{ fontSize: 9, padding: "2px 8px", borderRadius: 4, background: `${t.color}14`, border: `1px solid ${t.color}30`, color: t.color }}>{t.label}</div>)}
        </div>
        {data && (
          <div style={{ marginLeft: "auto", display: "flex", alignItems: "center", gap: 6, fontSize: 10, color: "#10b981", background: "rgba(16,185,129,.08)", border: "1px solid rgba(16,185,129,.2)", borderRadius: 5, padding: "3px 9px" }}>
            <span style={{ width: 5, height: 5, borderRadius: "50%", background: "#10b981", display: "inline-block" }} />
            {dataName} · {data.length}r
          </div>
        )}
        {/* API Key input */}
        <div style={{ marginLeft: data ? 10 : "auto", display: "flex", alignItems: "center", gap: 6 }}>
          <span style={{ fontSize: 9, color: "rgba(255,255,255,.3)", letterSpacing: ".06em", whiteSpace: "nowrap" }}>GROQ KEY</span>
          <input
            type="password"
            value={apiKey}
            onChange={e => setApiKey(e.target.value)}
            placeholder="gsk_xxxxxxxxxxxx"
            style={{ background: "rgba(255,255,255,.06)", border: `1px solid ${apiKey ? "rgba(16,185,129,.35)" : "rgba(255,255,255,.15)"}`, borderRadius: 5, padding: "4px 9px", fontSize: 11, color: "#e2e8f0", fontFamily: "monospace", width: 180, outline: "none" }}
          />
          {apiKey && <span style={{ fontSize: 12, color: "#10b981" }}>✓</span>}
        </div>
      </div>

      <div style={{ display: "flex", flex: 1, overflow: "hidden" }}>
        {/* SIDEBAR */}
        <div style={{ width: 210, flexShrink: 0, borderRight: "1px solid rgba(255,255,255,.06)", display: "flex", flexDirection: "column", background: "rgba(0,0,0,.18)" }}>
          <div style={{ display: "flex", borderBottom: "1px solid rgba(255,255,255,.06)" }}>
            {["data","chat"].map(t => (
              <button key={t} onClick={() => setTab(t)} style={{ flex: 1, padding: "9px 0", fontSize: 10, letterSpacing: ".06em", textTransform: "uppercase", background: tab === t ? "rgba(245,158,11,.1)" : "transparent", color: tab === t ? "#f59e0b" : "rgba(255,255,255,.3)", borderBottom: tab === t ? "2px solid #f59e0b" : "2px solid transparent" }}>
                {t === "data" ? "📁 Data" : "💬 Chat"}
              </button>
            ))}
          </div>

          {tab === "data" ? (
            <div style={{ padding: 12, flex: 1, overflowY: "auto" }}>
              <div
                onDrop={onDrop}
                onDragOver={e => { e.preventDefault(); setDrag(true); }}
                onDragLeave={() => setDrag(false)}
                onClick={() => !fileBusy && fileRef.current?.click()}
                style={{ border: `2px dashed ${drag ? "#f59e0b" : "rgba(245,158,11,.25)"}`, borderRadius: 8, padding: "18px 10px", textAlign: "center", cursor: fileBusy ? "wait" : "pointer", background: drag ? "rgba(245,158,11,.05)" : "transparent", transition: "all .2s", marginBottom: 10 }}
              >
                <div style={{ fontSize: 24, marginBottom: 5 }}>{fileBusy ? "⏳" : "📂"}</div>
                <div style={{ fontSize: 11, color: "rgba(255,255,255,.4)", marginBottom: 3 }}>{fileBusy ? "Reading…" : "Drop or click to upload"}</div>
                <div style={{ fontSize: 9, color: "rgba(255,255,255,.22)" }}>CSV · XLSX · XLS · TSV · ODS</div>
                <input ref={fileRef} type="file" accept=".csv,.xlsx,.xls,.xlsm,.tsv,.txt,.ods" onChange={onFileInput} style={{ display: "none" }} />
              </div>

              {fileErr && <div style={{ fontSize: 10, color: "#ef4444", background: "rgba(239,68,68,.08)", border: "1px solid rgba(239,68,68,.2)", borderRadius: 5, padding: "6px 9px", marginBottom: 9 }}>⚠ {fileErr}</div>}

              {data && (
                <div style={{ background: "rgba(16,185,129,.07)", border: "1px solid rgba(16,185,129,.2)", borderRadius: 6, padding: "8px 10px", marginBottom: 9 }}>
                  <div style={{ fontSize: 10, color: "#10b981", marginBottom: 2 }}>✓ {dataName}</div>
                  <div style={{ fontSize: 9, color: "rgba(255,255,255,.35)" }}>{data.length} rows · {Object.keys(data[0]||{}).length} cols</div>
                  <button onClick={() => { setData(null); setDataName(""); }} style={{ marginTop: 5, fontSize: 9, color: "rgba(255,255,255,.3)", background: "transparent", padding: 0 }}>✕ Remove</button>
                </div>
              )}

              <button onClick={dlSample} style={{ width: "100%", padding: "7px 0", background: "rgba(99,102,241,.1)", border: "1px solid rgba(99,102,241,.25)", borderRadius: 5, fontSize: 9, color: "#818cf8", letterSpacing: ".05em" }}>↓ SAMPLE CSV</button>

              <div style={{ marginTop: 16 }}>
                <div style={{ fontSize: 9, color: "rgba(255,255,255,.22)", letterSpacing: ".1em", marginBottom: 7 }}>FORMATS</div>
                {[["Conjoint","respondent_id, profile_id, rating, attr1…"],["Logit","choice(0/1), X1, X2, X3…"],["Ad Data","campaign, impressions, clicks, spend"],["Survey","respondent_id, Q1, Q2, Q3…"]].map(([n,c]) => (
                  <div key={n} style={{ marginBottom: 7, padding: "6px 8px", background: "rgba(255,255,255,.025)", borderRadius: 4, borderLeft: "2px solid rgba(245,158,11,.3)" }}>
                    <div style={{ fontSize: 9, color: "#f59e0b", marginBottom: 2 }}>{n}</div>
                    <div style={{ fontSize: 9, color: "rgba(255,255,255,.27)", lineHeight: 1.5 }}>{c}</div>
                  </div>
                ))}
              </div>
            </div>
          ) : (
            <div style={{ padding: 11, flex: 1, overflowY: "auto" }}>
              <div style={{ fontSize: 9, color: "rgba(255,255,255,.22)", letterSpacing: ".1em", marginBottom: 8 }}>QUICK PROMPTS</div>
              {["Analyze my data and compute part-worth utilities","Run a logit model — give choice probabilities","Simulate market share using the BTL rule","Which attribute matters most to customers?","Score my ad campaigns and find the best ROAS","Estimate customer lifetime value"].map((p, i) => (
                <button key={i} onClick={() => send(p)} style={{ width: "100%", textAlign: "left", padding: "7px 8px", marginBottom: 5, background: "rgba(255,255,255,.025)", border: "1px solid rgba(255,255,255,.06)", borderRadius: 5, fontSize: 10, color: "rgba(255,255,255,.42)", lineHeight: 1.5, transition: "all .15s" }}
                  onMouseEnter={e => { e.currentTarget.style.background="rgba(245,158,11,.07)"; e.currentTarget.style.color="#f59e0b"; e.currentTarget.style.borderColor="rgba(245,158,11,.2)"; }}
                  onMouseLeave={e => { e.currentTarget.style.background="rgba(255,255,255,.025)"; e.currentTarget.style.color="rgba(255,255,255,.42)"; e.currentTarget.style.borderColor="rgba(255,255,255,.06)"; }}
                >{p}</button>
              ))}
            </div>
          )}
        </div>

        {/* CHAT */}
        <div style={{ flex: 1, display: "flex", flexDirection: "column", overflow: "hidden" }}>
          <div style={{ flex: 1, overflowY: "auto", padding: "22px 26px" }}>
            {msgs.length === 0 && (
              <div style={{ textAlign: "center", paddingTop: 46, animation: "fadeUp .4s ease" }}>
                <div style={{ width: 58, height: 58, borderRadius: 13, margin: "0 auto 14px", background: "linear-gradient(135deg,#f59e0b,#ef4444)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>📈</div>
                <div style={{ fontSize: 19, fontWeight: 700, marginBottom: 7, letterSpacing: "-.4px" }}>Marketing Analytics</div>
                <div style={{ fontSize: 12.5, color: "rgba(255,255,255,.37)", maxWidth: 360, margin: "0 auto 24px", lineHeight: 1.65, fontFamily: "Georgia, serif" }}>Upload a CSV or Excel file from the Data tab, then ask questions — conjoint analysis, logit models, market share simulations, and more.</div>
                <div style={{ display: "flex", flexWrap: "wrap", gap: 7, justifyContent: "center", maxWidth: 460, margin: "0 auto" }}>
                  {[["◈","Part-Worth Utilities","#f59e0b"],["∿","Logit Models","#10b981"],["◍","Market Share","#6366f1"],["⚡","Ad Analytics","#ef4444"],["♾","CLV","#ec4899"],["⬡","Segmentation","#14b8a6"]].map(([ic,lb,cl]) => (
                    <div key={lb} style={{ padding: "6px 11px", borderRadius: 6, background: `${cl}12`, border: `1px solid ${cl}28`, fontSize: 11, color: cl, display: "flex", alignItems: "center", gap: 5 }}>
                      <span>{ic}</span><span>{lb}</span>
                    </div>
                  ))}
                </div>
              </div>
            )}

            {msgs.map((m, i) => <Msg key={i} m={m} />)}

            {busy && (
              <div style={{ display: "flex", gap: 10, marginBottom: 16 }}>
                <div style={{ width: 34, height: 34, borderRadius: 9, background: "linear-gradient(135deg,#f59e0b,#ef4444)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 12, fontWeight: 700, color: "#000", flexShrink: 0 }}>NX</div>
                <div style={{ background: "rgba(255,255,255,.04)", border: "1px solid rgba(255,255,255,.08)", borderRadius: "4px 14px 14px 14px", padding: "12px 16px" }}><Dots /></div>
              </div>
            )}

            {apiErr && <div style={{ background: "rgba(239,68,68,.08)", border: "1px solid rgba(239,68,68,.2)", borderRadius: 6, padding: "8px 12px", fontSize: 11, color: "#ef4444", marginBottom: 12 }}>⚠ {apiErr}</div>}

            <div ref={bottomRef} />
          </div>

          {/* INPUT BAR */}
          <div style={{ borderTop: "1px solid rgba(255,255,255,.06)", padding: "13px 20px 16px", background: "rgba(0,0,0,.18)" }}>
            {data && (
              <div style={{ display: "flex", alignItems: "center", gap: 7, marginBottom: 8, padding: "5px 10px", background: "rgba(16,185,129,.06)", border: "1px solid rgba(16,185,129,.18)", borderRadius: 5, fontSize: 10, color: "#6ee7b7" }}>
                <span>📊</span>
                <span>{dataName} · {data.length} rows</span>
                <button onClick={() => { setData(null); setDataName(""); }} style={{ marginLeft: "auto", background: "transparent", color: "rgba(255,255,255,.28)", fontSize: 13 }}>✕</button>
              </div>
            )}
            <div style={{ display: "flex", gap: 8, alignItems: "flex-end", background: "rgba(255,255,255,.04)", border: "1px solid rgba(255,255,255,.09)", borderRadius: 10, padding: "10px 12px", transition: "border-color .2s" }}
              onFocusCapture={e => e.currentTarget.style.borderColor = "rgba(245,158,11,.35)"}
              onBlurCapture={e => e.currentTarget.style.borderColor = "rgba(255,255,255,.09)"}
            >
              <button onClick={() => !fileBusy && fileRef.current?.click()} title="Upload file" style={{ width: 30, height: 30, borderRadius: 7, flexShrink: 0, background: fileBusy ? "rgba(255,255,255,.05)" : "rgba(245,158,11,.12)", border: `1px solid ${fileBusy ? "rgba(255,255,255,.08)" : "rgba(245,158,11,.22)"}`, color: fileBusy ? "rgba(255,255,255,.25)" : "#f59e0b", fontSize: 13, display: "flex", alignItems: "center", justifyContent: "center", cursor: fileBusy ? "wait" : "pointer" }}>
                {fileBusy ? "⏳" : "📁"}
              </button>
              <textarea rows={1} value={input}
                placeholder={data ? `Ask about ${dataName}…` : "Upload a file or type a question…"}
                onChange={e => { setInput(e.target.value); e.target.style.height = "auto"; e.target.style.height = Math.min(e.target.scrollHeight, 120) + "px"; }}
                onKeyDown={onKey}
              />
              <button onClick={() => send()} disabled={(!input.trim() && !data) || busy}
                style={{ width: 32, height: 32, borderRadius: 7, flexShrink: 0, background: (!input.trim() && !data) || busy ? "rgba(255,255,255,.06)" : "linear-gradient(135deg,#f59e0b,#ef4444)", display: "flex", alignItems: "center", justifyContent: "center", transition: "all .2s" }}>
                <svg width="13" height="13" viewBox="0 0 24 24" fill="none">
                  <path d="M22 2L11 13M22 2L15 22L11 13M11 13L2 9L22 2" stroke={(!input.trim() && !data) || busy ? "rgba(255,255,255,.2)" : "#000"} strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round" />
                </svg>
              </button>
            </div>
            <div style={{ textAlign: "center", fontSize: 9, color: "rgba(255,255,255,.16)", marginTop: 6, letterSpacing: ".04em" }}>
              ENTER to send · SHIFT+ENTER new line · 📁 CSV / XLSX / XLS / TSV / ODS
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
