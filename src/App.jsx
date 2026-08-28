import React, { useState, useRef, useCallback, useMemo } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import {
  BarChart, Bar, LineChart, Line, PieChart, Pie, Cell,
  XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, Legend
} from "recharts";

// ---------- design tokens ----------
const FONT_IMPORT = `@import url('https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;500;600;700&family=Inter:wght@400;500;600;700&display=swap');`;

const COLORS = {
  ink: "#16140f",
  panel: "#201c15",
  panel2: "#28231a",
  line: "#3a3527",
  paper: "#f2ead9",
  paperDim: "#b9ae95",
  amber: "#e2a336",
  amberBright: "#f7c15f",
  teal: "#4fb3a9",
  rust: "#c1502e",
};

const CHART_PALETTE = [COLORS.amber, COLORS.teal, "#8a7fc7", "#d9755f", "#7fae5a", "#c68fc0"];

// ---------- helpers: type inference ----------
function inferType(values) {
  const nonEmpty = values.filter((v) => v !== null && v !== undefined && v !== "");
  if (nonEmpty.length === 0) return "string";
  const numCount = nonEmpty.filter((v) => typeof v === "number" || (!isNaN(parseFloat(v)) && isFinite(v))).length;
  if (numCount / nonEmpty.length > 0.85) return "number";
  const dateCount = nonEmpty.filter((v) => !isNaN(Date.parse(v)) && /\d{4}|\d{1,2}[-/]\d{1,2}/.test(String(v))).length;
  if (dateCount / nonEmpty.length > 0.85) return "date";
  return "string";
}

function buildSchema(rows) {
  if (!rows.length) return [];
  const cols = Object.keys(rows[0]);
  return cols.map((name) => {
    const values = rows.slice(0, 200).map((r) => r[name]);
    const type = inferType(values);
    const samples = [...new Set(values.filter((v) => v !== "" && v !== null && v !== undefined))]
      .slice(0, 5)
      .map((v) => String(v));
    return { name, type, samples };
  });
}

// ---------- helpers: query plan execution ----------
function coerce(val, type) {
  if (val === null || val === undefined) return val;
  if (type === "number") {
    const n = typeof val === "number" ? val : parseFloat(val);
    return isNaN(n) ? val : n;
  }
  if (type === "date") {
    const d = new Date(val);
    return isNaN(d.getTime()) ? val : d.getTime();
  }
  return String(val).toLowerCase();
}

function matchFilter(rowVal, operator, filterVal, colType) {
  if (rowVal === undefined || rowVal === null) return false;
  const a = coerce(rowVal, colType);
  switch (operator) {
    case "=":
      return Array.isArray(filterVal)
        ? filterVal.map((v) => coerce(v, colType)).includes(a)
        : a === coerce(filterVal, colType);
    case "!=":
      return a !== coerce(filterVal, colType);
    case ">":
      return a > coerce(filterVal, colType);
    case "<":
      return a < coerce(filterVal, colType);
    case ">=":
      return a >= coerce(filterVal, colType);
    case "<=":
      return a <= coerce(filterVal, colType);
    case "contains":
      return String(rowVal).toLowerCase().includes(String(filterVal).toLowerCase());
    case "startsWith":
      return String(rowVal).toLowerCase().startsWith(String(filterVal).toLowerCase());
    case "in":
      return (Array.isArray(filterVal) ? filterVal : [filterVal])
        .map((v) => coerce(v, colType))
        .includes(a);
    default:
      return true;
  }
}

function aggregate(values, func) {
  const nums = values.map((v) => (typeof v === "number" ? v : parseFloat(v))).filter((n) => !isNaN(n));
  switch (func) {
    case "sum":
      return nums.reduce((a, b) => a + b, 0);
    case "avg":
      return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0;
    case "min":
      return nums.length ? Math.min(...nums) : null;
    case "max":
      return nums.length ? Math.max(...nums) : null;
    case "count":
      return values.length;
    case "count_distinct":
      return new Set(values).size;
    default:
      return null;
  }
}

function round(n) {
  if (typeof n !== "number") return n;
  return Math.round(n * 100) / 100;
}

function executePlan(rows, plan, schemaByName) {
  let out = rows;

  // filters
  if (Array.isArray(plan.filters)) {
    for (const f of plan.filters) {
      const colType = schemaByName[f.column]?.type || "string";
      out = out.filter((r) => matchFilter(r[f.column], f.operator, f.value, colType));
    }
  }

  const hasGroup = Array.isArray(plan.groupBy) && plan.groupBy.length > 0;
  const hasAgg = Array.isArray(plan.aggregations) && plan.aggregations.length > 0;

  if (hasGroup || hasAgg) {
    const groupCols = hasGroup ? plan.groupBy : [];
    const groups = new Map();
    for (const row of out) {
      const key = JSON.stringify(groupCols.map((c) => row[c]));
      if (!groups.has(key)) groups.set(key, { keyValues: groupCols.map((c) => row[c]), rows: [] });
      groups.get(key).rows.push(row);
    }
    let result = [...groups.values()].map((g) => {
      const record = {};
      groupCols.forEach((c, i) => (record[c] = g.keyValues[i]));
      (plan.aggregations || []).forEach((a) => {
        const alias = a.alias || `${a.func}_${a.column}`;
        record[alias] = round(aggregate(g.rows.map((r) => r[a.column]), a.func));
      });
      if (!plan.aggregations || plan.aggregations.length === 0) {
        record.count = g.rows.length;
      }
      return record;
    });
    out = result;
  } else if (Array.isArray(plan.columns) && plan.columns.length > 0) {
    out = out.map((r) => {
      const rec = {};
      plan.columns.forEach((c) => (rec[c] = r[c]));
      return rec;
    });
  }

  // sort
  if (Array.isArray(plan.sort) && plan.sort.length > 0) {
    out = [...out].sort((a, b) => {
      for (const s of plan.sort) {
        const av = a[s.column], bv = b[s.column];
        if (av === bv) continue;
        const dir = s.direction === "desc" ? -1 : 1;
        if (av === undefined || av === null) return 1;
        if (bv === undefined || bv === null) return -1;
        return av > bv ? dir : -dir;
      }
      return 0;
    });
  }

  if (typeof plan.limit === "number" && plan.limit > 0) {
    out = out.slice(0, plan.limit);
  }

  return out;
}

// ---------- API call ----------
async function askModel(question, schema, rowCount, fileName) {
  const schemaText = schema
    .map((c) => `- ${c.name} (${c.type}) e.g. [${c.samples.join(", ")}]`)
    .join("\n");

  const system = `You translate a plain-English question about a tabular dataset into a strict JSON query plan. Do not answer the question yourself; only produce the plan that a program will execute against the data.

Dataset: "${fileName}", ${rowCount} rows.
Columns:
${schemaText}

Respond with ONLY a JSON object (no markdown fences, no prose) matching this exact shape:
{
  "explanation": "one short sentence describing what the query does",
  "pseudo_sql": "a human-readable SELECT ... FROM dataset WHERE ... GROUP BY ... ORDER BY ... LIMIT ... string reflecting the plan",
  "filters": [{"column": "col_name", "operator": "=|!=|>|<|>=|<=|contains|startsWith|in", "value": "..."}],
  "groupBy": ["col_name"],
  "aggregations": [{"column": "col_name", "func": "sum|avg|min|max|count|count_distinct", "alias": "short_alias"}],
  "columns": ["col_name"],
  "sort": [{"column": "col_name_or_alias", "direction": "asc|desc"}],
  "limit": 100,
  "chartType": "bar|line|pie|none"
}

Rules:
- Only reference column names from the list above (or aggregation aliases you define).
- Omit "filters", "groupBy", "aggregations", "columns", "sort" entirely (do not include empty arrays) if not needed.
- If the question just wants to see rows, leave groupBy/aggregations out and optionally set columns/sort/limit.
- Default limit to 100 if the user doesn't specify one, unless they clearly want everything.
- Pick chartType "none" unless a bar/line/pie chart would clearly help (e.g. grouped aggregations).
- Use "pie" only for a single aggregation over a small number of groups.`;

  const response = await fetch("/api/query", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ system, question }),
  });

  if (!response.ok) {
    const body = await response.json().catch(() => ({}));
    throw new Error(body.error || `API error ${response.status}`);
  }
  const data = await response.json();
  const textBlock = data.content.find((b) => b.type === "text");
  if (!textBlock) throw new Error("No text response from model");
  const cleaned = textBlock.text.replace(/```json|```/g, "").trim();
  let plan;
  try {
    plan = JSON.parse(cleaned);
  } catch (e) {
    throw new Error("Could not parse query plan from model response");
  }
  return plan;
}

// ---------- UI subcomponents ----------
function Dropzone({ onFile, dragActive, setDragActive }) {
  const inputRef = useRef(null);
  return (
    <div
      onDragOver={(e) => { e.preventDefault(); setDragActive(true); }}
      onDragLeave={() => setDragActive(false)}
      onDrop={(e) => {
        e.preventDefault();
        setDragActive(false);
        if (e.dataTransfer.files?.[0]) onFile(e.dataTransfer.files[0]);
      }}
      onClick={() => inputRef.current?.click()}
      style={{
        border: `1.5px dashed ${dragActive ? COLORS.amber : COLORS.line}`,
        borderRadius: 4,
        padding: "40px 24px",
        textAlign: "center",
        cursor: "pointer",
        background: dragActive ? "rgba(226,163,54,0.06)" : "transparent",
        transition: "all 0.15s ease",
      }}
    >
      <input
        ref={inputRef}
        type="file"
        accept=".csv,.tsv,.xlsx,.xls"
        style={{ display: "none" }}
        onChange={(e) => e.target.files?.[0] && onFile(e.target.files[0])}
      />
      <div style={{ fontFamily: "'JetBrains Mono', monospace", color: COLORS.amber, fontSize: 13, letterSpacing: 1, marginBottom: 8 }}>
        [ DROP FILE OR CLICK TO LOAD ]
      </div>
      <div style={{ color: COLORS.paperDim, fontSize: 13 }}>
        .csv, .tsv, or .xlsx — parsed locally in your browser
      </div>
    </div>
  );
}

function SchemaPill({ col }) {
  const typeColor = col.type === "number" ? COLORS.teal : col.type === "date" ? "#8a7fc7" : COLORS.amber;
  return (
    <div
      style={{
        border: `1px solid ${COLORS.line}`,
        borderRadius: 4,
        padding: "6px 10px",
        display: "flex",
        alignItems: "baseline",
        gap: 6,
        background: COLORS.panel2,
      }}
      title={col.samples.join(", ")}
    >
      <span style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: 12.5, color: COLORS.paper }}>{col.name}</span>
      <span style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: 10.5, color: typeColor, textTransform: "uppercase", letterSpacing: 0.5 }}>
        {col.type}
      </span>
    </div>
  );
}

function ResultTable({ rows }) {
  if (!rows.length) return <div style={{ color: COLORS.paperDim, fontSize: 13, padding: "16px 0" }}>No rows matched.</div>;
  const cols = Object.keys(rows[0]);
  return (
    <div style={{ overflowX: "auto", border: `1px solid ${COLORS.line}`, borderRadius: 4 }}>
      <table style={{ borderCollapse: "collapse", width: "100%", fontFamily: "'JetBrains Mono', monospace", fontSize: 12.5 }}>
        <thead>
          <tr>
            {cols.map((c) => (
              <th
                key={c}
                style={{
                  textAlign: "left",
                  padding: "8px 12px",
                  borderBottom: `1px solid ${COLORS.line}`,
                  color: COLORS.amber,
                  background: COLORS.panel2,
                  whiteSpace: "nowrap",
                  position: "sticky",
                  top: 0,
                }}
              >
                {c}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {rows.map((r, i) => (
            <tr key={i} style={{ background: i % 2 ? "transparent" : "rgba(255,255,255,0.015)" }}>
              {cols.map((c) => (
                <td key={c} style={{ padding: "7px 12px", borderBottom: `1px solid ${COLORS.line}`, color: COLORS.paper, whiteSpace: "nowrap" }}>
                  {typeof r[c] === "number" ? r[c].toLocaleString() : String(r[c] ?? "")}
                </td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function ResultChart({ rows, plan }) {
  if (!rows.length || plan.chartType === "none" || !plan.chartType) return null;
  const cols = Object.keys(rows[0]);
  const groupCol = (plan.groupBy && plan.groupBy[0]) || cols[0];
  const valueCol = cols.find((c) => c !== groupCol && typeof rows[0][c] === "number") || cols[1];
  if (!valueCol) return null;

  const chartData = rows.slice(0, 20);

  return (
    <div style={{ width: "100%", height: 280, marginBottom: 20 }}>
      <ResponsiveContainer width="100%" height="100%">
        {plan.chartType === "line" ? (
          <LineChart data={chartData}>
            <CartesianGrid stroke={COLORS.line} strokeDasharray="3 3" />
            <XAxis dataKey={groupCol} stroke={COLORS.paperDim} tick={{ fontSize: 11, fontFamily: "JetBrains Mono" }} />
            <YAxis stroke={COLORS.paperDim} tick={{ fontSize: 11, fontFamily: "JetBrains Mono" }} />
            <Tooltip contentStyle={{ background: COLORS.panel2, border: `1px solid ${COLORS.line}`, fontFamily: "JetBrains Mono", fontSize: 12 }} />
            <Line type="monotone" dataKey={valueCol} stroke={COLORS.amber} strokeWidth={2} dot={{ r: 3 }} />
          </LineChart>
        ) : plan.chartType === "pie" ? (
          <PieChart>
            <Pie data={chartData} dataKey={valueCol} nameKey={groupCol} outerRadius={100} label={{ fontSize: 11, fontFamily: "JetBrains Mono", fill: COLORS.paper }}>
              {chartData.map((_, i) => <Cell key={i} fill={CHART_PALETTE[i % CHART_PALETTE.length]} />)}
            </Pie>
            <Tooltip contentStyle={{ background: COLORS.panel2, border: `1px solid ${COLORS.line}`, fontFamily: "JetBrains Mono", fontSize: 12 }} />
            <Legend wrapperStyle={{ fontSize: 11, fontFamily: "JetBrains Mono" }} />
          </PieChart>
        ) : (
          <BarChart data={chartData}>
            <CartesianGrid stroke={COLORS.line} strokeDasharray="3 3" />
            <XAxis dataKey={groupCol} stroke={COLORS.paperDim} tick={{ fontSize: 11, fontFamily: "JetBrains Mono" }} interval={0} angle={-20} textAnchor="end" height={60} />
            <YAxis stroke={COLORS.paperDim} tick={{ fontSize: 11, fontFamily: "JetBrains Mono" }} />
            <Tooltip contentStyle={{ background: COLORS.panel2, border: `1px solid ${COLORS.line}`, fontFamily: "JetBrains Mono", fontSize: 12 }} />
            <Bar dataKey={valueCol} fill={COLORS.amber} radius={[3, 3, 0, 0]} />
          </BarChart>
        )}
      </ResponsiveContainer>
    </div>
  );
}

// ---------- main app ----------
export default function DataQueryConsole() {
  const [rows, setRows] = useState([]);
  const [schema, setSchema] = useState([]);
  const [fileName, setFileName] = useState("");
  const [dragActive, setDragActive] = useState(false);
  const [loadError, setLoadError] = useState("");

  const [question, setQuestion] = useState("");
  const [loading, setLoading] = useState(false);
  const [history, setHistory] = useState([]); // {id, question, plan, rows, error}
  const [activeId, setActiveId] = useState(null);

  const schemaByName = useMemo(() => {
    const m = {};
    schema.forEach((c) => (m[c.name] = c));
    return m;
  }, [schema]);

  const active = history.find((h) => h.id === activeId);

  const suggestions = useMemo(() => {
    if (!schema.length) return [];
    const numeric = schema.find((c) => c.type === "number");
    const categorical = schema.find((c) => c.type === "string");
    const s = [`Show the first 15 rows`];
    if (numeric && categorical) s.push(`Total ${numeric.name} by ${categorical.name}`);
    if (numeric) s.push(`Top 10 rows sorted by ${numeric.name}, highest first`);
    if (categorical) s.push(`Count of rows for each ${categorical.name}`);
    return s;
  }, [schema]);

  const handleFile = useCallback((file) => {
    setLoadError("");
    const name = file.name;
    const isExcel = /\.(xlsx|xls)$/i.test(name);
    setFileName(name);

    if (isExcel) {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const wb = XLSX.read(e.target.result, { type: "array" });
          const sheet = wb.Sheets[wb.SheetNames[0]];
          const json = XLSX.utils.sheet_to_json(sheet, { defval: "" });
          if (!json.length) { setLoadError("That sheet looks empty."); return; }
          setRows(json);
          setSchema(buildSchema(json));
          setHistory([]);
          setActiveId(null);
        } catch (err) {
          setLoadError("Couldn't read that spreadsheet: " + err.message);
        }
      };
      reader.readAsArrayBuffer(file);
    } else {
      Papa.parse(file, {
        header: true,
        dynamicTyping: true,
        skipEmptyLines: true,
        complete: (res) => {
          if (res.errors?.length && !res.data.length) {
            setLoadError("Couldn't parse that file as CSV/TSV.");
            return;
          }
          setRows(res.data);
          setSchema(buildSchema(res.data));
          setHistory([]);
          setActiveId(null);
        },
        error: (err) => setLoadError("Couldn't parse that file: " + err.message),
      });
    }
  }, []);

  const runQuery = useCallback(async (q) => {
    const text = (q ?? question).trim();
    if (!text || !rows.length || loading) return;
    setLoading(true);
    const id = Date.now();
    try {
      const plan = await askModel(text, schema, rows.length, fileName);
      const resultRows = executePlan(rows, plan, schemaByName);
      const entry = { id, question: text, plan, rows: resultRows, error: null };
      setHistory((h) => [entry, ...h]);
      setActiveId(id);
    } catch (err) {
      const entry = { id, question: text, plan: null, rows: [], error: err.message || "Something went wrong." };
      setHistory((h) => [entry, ...h]);
      setActiveId(id);
    } finally {
      setLoading(false);
      setQuestion("");
    }
  }, [question, rows, schema, schemaByName, fileName, loading]);

  return (
    <div style={{
      background: COLORS.ink,
      minHeight: "100%",
      color: COLORS.paper,
      fontFamily: "'Inter', sans-serif",
      padding: "28px 20px 60px",
    }}>
      <style>{FONT_IMPORT}
        {`
        ::selection { background: ${COLORS.amber}; color: ${COLORS.ink}; }
        input::placeholder { color: ${COLORS.paperDim}; opacity: 0.7; }
        @keyframes blink { 0%, 49% { opacity: 1; } 50%, 100% { opacity: 0; } }
        `}
      </style>

      <div style={{ maxWidth: 880, margin: "0 auto" }}>
        {/* header */}
        <div style={{ marginBottom: 28 }}>
          <div style={{ display: "flex", alignItems: "baseline", gap: 10 }}>
            <div style={{ width: 8, height: 8, borderRadius: "50%", background: rows.length ? COLORS.teal : COLORS.rust }} />
            <h1 style={{
              fontFamily: "'JetBrains Mono', monospace",
              fontSize: 22,
              fontWeight: 700,
              letterSpacing: 0.5,
              margin: 0,
              color: COLORS.paper,
            }}>
              QUERY CONSOLE
            </h1>
          </div>
          <p style={{ color: COLORS.paperDim, fontSize: 13.5, marginTop: 6, marginLeft: 18 }}>
            Load a dataset, ask a question in plain English, get back a real query and its result.
          </p>
        </div>

        {/* data source panel */}
        <div style={{ background: COLORS.panel, border: `1px solid ${COLORS.line}`, borderRadius: 6, padding: 18, marginBottom: 20 }}>
          {!rows.length ? (
            <>
              <Dropzone onFile={handleFile} dragActive={dragActive} setDragActive={setDragActive} />
              {loadError && <div style={{ color: COLORS.rust, fontSize: 13, marginTop: 10, fontFamily: "'JetBrains Mono', monospace" }}>! {loadError}</div>}
            </>
          ) : (
            <div>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
                <div style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: 13, color: COLORS.paper }}>
                  <span style={{ color: COLORS.amber }}>{fileName}</span>
                  <span style={{ color: COLORS.paperDim }}> · {rows.length.toLocaleString()} rows · {schema.length} columns</span>
                </div>
                <label style={{ fontSize: 12, color: COLORS.paperDim, cursor: "pointer", textDecoration: "underline" }}>
                  load a different file
                  <input type="file" accept=".csv,.tsv,.xlsx,.xls" style={{ display: "none" }}
                    onChange={(e) => e.target.files?.[0] && handleFile(e.target.files[0])} />
                </label>
              </div>
              <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
                {schema.map((c) => <SchemaPill key={c.name} col={c} />)}
              </div>
            </div>
          )}
        </div>

        {/* ask panel */}
        {rows.length > 0 && (
          <div style={{ background: COLORS.panel, border: `1px solid ${COLORS.line}`, borderRadius: 6, padding: 18, marginBottom: 20 }}>
            <div style={{ display: "flex", gap: 8 }}>
              <div style={{ flex: 1, display: "flex", alignItems: "center", border: `1px solid ${COLORS.line}`, borderRadius: 4, padding: "0 12px", background: COLORS.ink }}>
                <span style={{ color: COLORS.amber, fontFamily: "'JetBrains Mono', monospace", marginRight: 8 }}>&gt;</span>
                <input
                  value={question}
                  onChange={(e) => setQuestion(e.target.value)}
                  onKeyDown={(e) => { if (e.key === "Enter") runQuery(); }}
                  placeholder="e.g. total revenue by region, sorted highest first"
                  style={{
                    flex: 1,
                    background: "transparent",
                    border: "none",
                    outline: "none",
                    color: COLORS.paper,
                    fontFamily: "'JetBrains Mono', monospace",
                    fontSize: 13.5,
                    padding: "11px 0",
                  }}
                />
              </div>
              <button
                onClick={() => runQuery()}
                disabled={loading || !question.trim()}
                style={{
                  fontFamily: "'JetBrains Mono', monospace",
                  fontSize: 13,
                  fontWeight: 600,
                  letterSpacing: 0.5,
                  padding: "0 20px",
                  border: `1px solid ${COLORS.amber}`,
                  borderRadius: 4,
                  background: loading || !question.trim() ? "transparent" : COLORS.amber,
                  color: loading || !question.trim() ? COLORS.amber : COLORS.ink,
                  cursor: loading || !question.trim() ? "default" : "pointer",
                  opacity: loading ? 0.6 : 1,
                }}
              >
                {loading ? "RUNNING…" : "RUN"}
              </button>
            </div>

            {!history.length && suggestions.length > 0 && (
              <div style={{ display: "flex", flexWrap: "wrap", gap: 8, marginTop: 14 }}>
                {suggestions.map((s) => (
                  <button
                    key={s}
                    onClick={() => runQuery(s)}
                    style={{
                      fontSize: 12,
                      color: COLORS.paperDim,
                      background: "transparent",
                      border: `1px solid ${COLORS.line}`,
                      borderRadius: 20,
                      padding: "5px 12px",
                      cursor: "pointer",
                      fontFamily: "'Inter', sans-serif",
                    }}
                  >
                    {s}
                  </button>
                ))}
              </div>
            )}
          </div>
        )}

        {/* results */}
        {history.length > 0 && (
          <div style={{ display: "flex", gap: 16 }}>
            {/* history rail */}
            <div style={{ width: 180, flexShrink: 0 }}>
              <div style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: 10.5, color: COLORS.paperDim, letterSpacing: 1, marginBottom: 8 }}>
                HISTORY
              </div>
              <div style={{ display: "flex", flexDirection: "column", gap: 4, maxHeight: 500, overflowY: "auto" }}>
                {history.map((h) => (
                  <button
                    key={h.id}
                    onClick={() => setActiveId(h.id)}
                    style={{
                      textAlign: "left",
                      fontSize: 12,
                      padding: "8px 10px",
                      borderRadius: 4,
                      border: `1px solid ${h.id === activeId ? COLORS.amber : "transparent"}`,
                      background: h.id === activeId ? COLORS.panel2 : "transparent",
                      color: h.error ? COLORS.rust : COLORS.paper,
                      cursor: "pointer",
                      fontFamily: "'Inter', sans-serif",
                      lineHeight: 1.3,
                    }}
                  >
                    {h.question}
                  </button>
                ))}
              </div>
            </div>

            {/* active result */}
            <div style={{ flex: 1, minWidth: 0 }}>
              {active?.error ? (
                <div style={{ border: `1px solid ${COLORS.rust}`, borderRadius: 6, padding: 16, color: COLORS.rust, fontFamily: "'JetBrains Mono', monospace", fontSize: 13 }}>
                  ! {active.error}
                </div>
              ) : active ? (
                <>
                  <div style={{
                    background: COLORS.panel2,
                    border: `1px solid ${COLORS.line}`,
                    borderRadius: 6,
                    padding: "12px 16px",
                    marginBottom: 16,
                    fontFamily: "'JetBrains Mono', monospace",
                    fontSize: 12.5,
                    color: COLORS.amberBright,
                    overflowX: "auto",
                    whiteSpace: "pre",
                  }}>
                    {active.plan.pseudo_sql}<span style={{ animation: "blink 1s step-start infinite" }}>▊</span>
                  </div>
                  <div style={{ color: COLORS.paperDim, fontSize: 13, marginBottom: 16 }}>
                    {active.plan.explanation} — {active.rows.length.toLocaleString()} row{active.rows.length === 1 ? "" : "s"} returned
                  </div>
                  <ResultChart rows={active.rows} plan={active.plan} />
                  <ResultTable rows={active.rows} />
                </>
              ) : null}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
