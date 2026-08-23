import React, { useState, useCallback, useMemo, useRef, useEffect } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import {
  ResponsiveContainer, LineChart, Line, AreaChart, Area, BarChart, Bar,
  PieChart, Pie, Cell, ScatterChart, Scatter, XAxis, YAxis, CartesianGrid, Tooltip,
} from "recharts";
import {
  Upload, FileSpreadsheet, ArrowRight, TrendingUp, TrendingDown, Search, ChevronUp, ChevronDown,
  X, RotateCcw, Download, ArrowUpRight, AlertCircle, CheckCircle2, Filter as FilterIcon, Plus,
  MessageCircleQuestion, Printer, Check, FileText, PenSquare, Trash2, LayoutGrid, Sliders,
} from "lucide-react";

/* ----------------------------------------------------------------------- */
/*  TOKENS                                                                  */
/* ----------------------------------------------------------------------- */

const Tokens = () => (
  <style>{`
    :root{
      --bg:#F7F7F4; --surface:#FFFFFF; --ink:#14171C; --ink-2:#5A5F6B; --ink-3:#8B909C;
      --line:#E4E4DF; --line-2:#EDEDE8;
      --accent:#2C4BFF; --accent-ink:#16267A; --accent-soft:#EBEFFF;
      --positive:#1E8E5A; --positive-soft:#E7F5EE;
      --negative:#D6483F; --negative-soft:#FBEAE9;
      --warn:#B8720A; --warn-soft:#FBF1E1;
      --radius:10px;
      --shadow-sm:0 1px 2px rgba(20,23,28,0.05), 0 1px 1px rgba(20,23,28,0.04);
      --shadow-md:0 4px 16px rgba(20,23,28,0.06), 0 1px 2px rgba(20,23,28,0.04);
    }
    .dw{ background:var(--bg); color:var(--ink); font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Inter,Helvetica,Arial,sans-serif; }
    .dw-mono{ font-family:ui-monospace,SFMono-Regular,"IBM Plex Mono",Menlo,Consolas,monospace; }
    .dw-display{ letter-spacing:-0.03em; font-weight:650; }
    .dw-eyebrow{ font-family:ui-monospace,SFMono-Regular,"IBM Plex Mono",Menlo,Consolas,monospace; letter-spacing:0.08em; text-transform:uppercase; font-size:11px; color:var(--ink-3); }
    .dw-surface{ background:var(--surface); }
    .dw-border{ border:1px solid var(--line); }
    .dw-card{ background:var(--surface); border:1px solid var(--line); border-radius:var(--radius); box-shadow:var(--shadow-sm); }
    .dw-card:hover{ box-shadow:var(--shadow-md); }
    .dw-ink2{ color:var(--ink-2); }
    .dw-ink3{ color:var(--ink-3); }
    .dw-accent{ color:var(--accent); }
    .dw-bg-accent{ background:var(--accent); }
    .dw-bg-accent-soft{ background:var(--accent-soft); }
    .dw-positive{ color:var(--positive); }
    .dw-negative{ color:var(--negative); }
    .dw-warn{ color:var(--warn); }
    .btn-primary{ background:var(--ink); color:#fff; border-radius:8px; font-weight:600; transition:transform .15s ease, background .15s ease; }
    .btn-primary:hover{ background:var(--accent-ink); transform:translateY(-1px); }
    .btn-accent{ background:var(--accent); color:#fff; border-radius:8px; font-weight:600; transition:transform .15s ease, box-shadow .15s ease; }
    .btn-accent:hover{ box-shadow:var(--shadow-md); transform:translateY(-1px); }
    .btn-accent:disabled{ opacity:.45; cursor:not-allowed; transform:none; box-shadow:none; }
    .btn-ghost{ background:transparent; color:var(--ink); border:1px solid var(--line); border-radius:8px; font-weight:600; transition:border-color .15s ease, background .15s ease; }
    .btn-ghost:hover{ background:var(--line-2); border-color:var(--ink-3); }
    .btn-chip{ background:var(--surface); color:var(--ink-2); border:1px solid var(--line); border-radius:999px; font-weight:500; transition:all .15s ease; }
    .btn-chip:hover{ border-color:var(--accent); color:var(--accent-ink); background:var(--accent-soft); }
    .btn-chip[aria-pressed="true"]{ background:var(--ink); color:#fff; border-color:var(--ink); }
    .dw-fade-in{ animation:dwFadeIn .45s ease both; }
    .dw-rise{ animation:dwRise .5s cubic-bezier(.2,.7,.2,1) both; }
    @keyframes dwFadeIn{ from{opacity:0} to{opacity:1} }
    @keyframes dwRise{ from{opacity:0; transform:translateY(10px)} to{opacity:1; transform:translateY(0)} }
    .dw-grid-bg{ background-image: linear-gradient(var(--line-2) 1px, transparent 1px), linear-gradient(90deg, var(--line-2) 1px, transparent 1px); background-size: 28px 28px; }
    .dw-skeleton{ background:linear-gradient(90deg, var(--line-2) 25%, #f3f3ef 37%, var(--line-2) 63%); background-size:400% 100%; animation:dwShimmer 1.4s ease infinite; border-radius:6px; }
    @keyframes dwShimmer{ 0%{background-position:100% 50%} 100%{background-position:0 50%} }
    @media (prefers-reduced-motion: reduce){ .dw-fade-in,.dw-rise,.dw-skeleton{ animation:none !important; } }
    .dw-focus:focus-visible{ outline:2px solid var(--accent); outline-offset:2px; border-radius:6px; }
    .dw-scrollbar::-webkit-scrollbar{ height:8px; width:8px; }
    .dw-scrollbar::-webkit-scrollbar-thumb{ background:var(--line); border-radius:8px; }
    .dw-seg{ display:inline-flex; border:1px solid var(--line); border-radius:8px; overflow:hidden; }
    .dw-seg button{ background:var(--surface); border:none; padding:5px 10px; font-size:11.5px; font-weight:600; color:var(--ink-2); cursor:pointer; }
    .dw-seg button + button{ border-left:1px solid var(--line); }
    .dw-seg button[aria-pressed="true"]{ background:var(--ink); color:#fff; }
    .dw-toolbar-label{ font-family:ui-monospace,SFMono-Regular,"IBM Plex Mono",Menlo,Consolas,monospace; font-size:10px; letter-spacing:0.06em; text-transform:uppercase; color:var(--ink-3); margin-right:2px; }
    .dw-overlay{ position:fixed; inset:0; background:rgba(20,23,28,0.5); z-index:60; display:flex; align-items:center; justify-content:center; padding:20px; }
    .dw-check{ width:15px; height:15px; border-radius:4px; border:1.5px solid var(--line); display:inline-flex; align-items:center; justify-content:center; flex-shrink:0; }
    .dw-check[data-checked="true"]{ background:var(--ink); border-color:var(--ink); }
    @media print{
      .dw-noprint{ display:none !important; }
      .dw-card{ box-shadow:none !important; break-inside:avoid; }
      body,.dw{ background:#fff !important; }
    }
  `}</style>
);

/* ----------------------------------------------------------------------- */
/*  DATA HELPERS                                                            */
/* ----------------------------------------------------------------------- */

const MONTHS = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
const BOOL_TRUE = new Set(["true","yes","y","active","1"]);
const BOOL_FALSE = new Set(["false","no","n","inactive","0"]);

function titleCase(s) {
  return String(s || "").replace(/[_-]+/g, " ").replace(/\s+/g, " ").trim()
    .split(" ").map((w) => (w.length ? w[0].toUpperCase() + w.slice(1) : w)).join(" ");
}
function toNumber(v) {
  if (v === null || v === undefined || v === "") return null;
  if (typeof v === "number") return isNaN(v) ? null : v;
  const cleaned = String(v).replace(/[$,€£%\s]/g, "");
  if (cleaned === "" || cleaned === "-") return null;
  const n = parseFloat(cleaned);
  return isNaN(n) ? null : n;
}
function toDate(v) {
  if (v === null || v === undefined || v === "") return null;
  if (v instanceof Date && !isNaN(v.getTime())) return v;
  const s = String(v).trim();
  if (/^\d+$/.test(s)) return null;
  const d = new Date(s);
  if (!isNaN(d.getTime()) && /[-/]|[A-Za-z]{3}/.test(s)) return d;
  return null;
}
function isEmptyCell(v) { return v === null || v === undefined || String(v).trim() === ""; }
function formatMoney(n) {
  if (n === null || n === undefined || isNaN(n)) return "—";
  const abs = Math.abs(n);
  if (abs >= 1_000_000) return (n / 1_000_000).toFixed(1).replace(/\.0$/, "") + "M";
  if (abs >= 1_000) return (n / 1_000).toFixed(1).replace(/\.0$/, "") + "K";
  return n.toFixed(n % 1 === 0 ? 0 : 2);
}
function formatCurrency(n) { if (n === null || n === undefined || isNaN(n)) return "—"; return "$" + formatMoney(n); }
function quarterOf(d) { return Math.floor(d.getMonth() / 3) + 1; }
function startOfWeek(d) { const x = new Date(d); const day = x.getDay(); const diff = (day === 0 ? -6 : 1) - day; x.setDate(x.getDate() + diff); return x; }

/* ---- column classification ---- */

function isIdentifierColumn(name, values) {
  const nameHints = /(^|_| )id($|_| )|identifier|^id$|order id|customer id|product id|employee id|transaction id/i.test(name);
  if (!nameHints) return false;
  const nonEmpty = values.filter((v) => !isEmptyCell(v));
  if (nonEmpty.length < 5) return false;
  const uniqueRatio = new Set(nonEmpty.map(String)).size / nonEmpty.length;
  return uniqueRatio > 0.9;
}
function isBooleanColumn(values) {
  const nonEmpty = values.filter((v) => !isEmptyCell(v)).map((v) => String(v).trim().toLowerCase());
  if (nonEmpty.length < 3) return false;
  const distinct = new Set(nonEmpty);
  if (distinct.size > 2) return false;
  return [...distinct].every((v) => BOOL_TRUE.has(v) || BOOL_FALSE.has(v));
}
function classifyColumn(name, rawValues) {
  const values = rawValues.filter((v) => !isEmptyCell(v)).slice(0, 300);
  if (values.length === 0) return "categorical";
  if (isIdentifierColumn(name, rawValues)) return "identifier";
  if (isBooleanColumn(values)) return "boolean";
  const numCount = values.filter((v) => toNumber(v) !== null).length;
  const dateCount = values.filter((v) => toDate(v) !== null).length;
  const nameHintsDate = /date|month|year|time|created|updated|period/i.test(name);
  if (dateCount / values.length > 0.85 || (dateCount / values.length > 0.55 && nameHintsDate)) return "date";
  if (numCount / values.length > 0.7) return "numeric";
  return "categorical";
}
function buildColumns(rows) {
  if (!rows.length) return [];
  const names = Object.keys(rows[0]);
  return names.map((name) => ({ name, type: classifyColumn(name, rows.map((r) => r[name])) }));
}

/* ---- aggregation ---- */

function sumCol(rows, col) { let s = 0; for (const r of rows) { const n = toNumber(r[col]); if (n !== null) s += n; } return s; }

function countByCategory(rows, col, topN = 8) {
  const map = {};
  for (const r of rows) {
    const raw = r[col];
    const key = isEmptyCell(raw) ? "Unspecified" : String(raw).trim();
    map[key] = (map[key] || 0) + 1;
  }
  const entries = Object.entries(map).sort((a, b) => b[1] - a[1]);
  const top = entries.slice(0, topN);
  const rest = entries.slice(topN);
  if (rest.length) top.push(["Other", rest.reduce((s, e) => s + e[1], 0)]);
  return top.map(([name, value]) => ({ name, value }));
}
function aggByCategory(rows, catCol, numCol, agg = "sum", topN = 7) {
  const sums = {}; const counts = {};
  for (const r of rows) {
    const raw = r[catCol];
    const key = isEmptyCell(raw) ? "Unspecified" : String(raw).trim();
    const n = toNumber(r[numCol]);
    if (n !== null) { sums[key] = (sums[key] || 0) + n; counts[key] = (counts[key] || 0) + 1; }
  }
  let map = sums;
  if (agg === "avg") { map = {}; for (const k in sums) map[k] = sums[k] / counts[k]; }
  const entries = Object.entries(map).sort((a, b) => b[1] - a[1]);
  const top = entries.slice(0, topN);
  const rest = entries.slice(topN);
  if (rest.length && agg === "sum") {
    const restSum = rest.reduce((s, e) => s + e[1], 0);
    if (restSum > 0) top.push(["Other", restSum]);
  }
  return top.map(([name, value]) => ({ name, value: Math.round(value * 100) / 100 }));
}
/* generalized aggregator used by the custom chart builder */
function aggregateByColumn(rows, catCol, numCol, agg = "sum", topN = 10) {
  const buckets = {};
  for (const r of rows) {
    const raw = catCol ? r[catCol] : "All";
    const key = isEmptyCell(raw) ? "Unspecified" : String(raw).trim();
    if (!buckets[key]) buckets[key] = [];
    if (agg === "count") { buckets[key].push(1); continue; }
    const n = numCol ? toNumber(r[numCol]) : null;
    if (n !== null) buckets[key].push(n);
  }
  let entries = Object.entries(buckets).map(([name, vals]) => {
    if (agg === "count") return [name, vals.length];
    if (!vals.length) return [name, 0];
    if (agg === "avg") return [name, vals.reduce((a, b) => a + b, 0) / vals.length];
    if (agg === "min") return [name, Math.min(...vals)];
    if (agg === "max") return [name, Math.max(...vals)];
    return [name, vals.reduce((a, b) => a + b, 0)];
  });
  entries.sort((a, b) => b[1] - a[1]);
  const top = topN === "all" ? entries : entries.slice(0, topN);
  return top.map(([name, value]) => ({ name, value: Math.round(value * 100) / 100 }));
}

function inferGranularity(dates) {
  if (dates.length < 2) return "month";
  const sorted = [...dates].sort((a, b) => a - b);
  const rangeDays = (sorted[sorted.length - 1] - sorted[0]) / 86400000;
  if (rangeDays <= 45) return "day";
  if (rangeDays <= 180) return "week";
  if (rangeDays <= 800) return "month";
  return "quarter";
}
function periodKeyAndLabel(d, granularity) {
  if (granularity === "day") { const key = d.toISOString().slice(0, 10); return { key, label: `${MONTHS[d.getMonth()]} ${d.getDate()}` }; }
  if (granularity === "week") { const s = startOfWeek(d); const key = s.toISOString().slice(0, 10); return { key, label: `${MONTHS[s.getMonth()]} ${s.getDate()}` }; }
  if (granularity === "quarter") { const q = quarterOf(d); const key = `${d.getFullYear()}-Q${q}`; return { key, label: `Q${q} '${String(d.getFullYear()).slice(2)}` }; }
  const key = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
  return { key, label: `${MONTHS[d.getMonth()]} '${String(d.getFullYear()).slice(2)}` };
}
function seriesByPeriod(rows, dateCol, numCol, granularity) {
  const map = {}; const labels = {};
  for (const r of rows) {
    const d = toDate(r[dateCol]);
    const n = toNumber(r[numCol]);
    if (d && n !== null) {
      const { key, label } = periodKeyAndLabel(d, granularity);
      map[key] = (map[key] || 0) + n;
      labels[key] = label;
    }
  }
  const keys = Object.keys(map).sort();
  const capMap = { day: 30, week: 16, month: 12, quarter: 8 };
  const cap = capMap[granularity] || 12;
  const last = keys.slice(-cap);
  return last.map((k) => ({ key: k, month: labels[k], value: Math.round(map[k] * 100) / 100 }));
}

function iqrOutliers(values) {
  const sorted = [...values].sort((a, b) => a - b);
  const q = (p) => { const idx = (sorted.length - 1) * p; const lo = Math.floor(idx), hi = Math.ceil(idx); return lo === hi ? sorted[lo] : sorted[lo] + (sorted[hi] - sorted[lo]) * (idx - lo); };
  const q1 = q(0.25), q3 = q(0.75), iqr = q3 - q1;
  return { lower: q1 - 1.5 * iqr, upper: q3 + 1.5 * iqr, q1, q3 };
}
function detectOutliers(rows, col) {
  const vals = rows.map((r) => toNumber(r[col])).filter((v) => v !== null);
  if (vals.length < 8) return { count: 0 };
  const { lower, upper } = iqrOutliers(vals);
  const outliers = vals.filter((v) => v < lower || v > upper);
  return { count: outliers.length, max: Math.max(...vals), upper, lower };
}
function countDuplicates(rows) {
  const seen = new Map(); let dup = 0;
  for (const r of rows) { const sig = JSON.stringify(r); const c = seen.get(sig) || 0; if (c >= 1) dup++; seen.set(sig, c + 1); }
  return dup;
}
function computeTrend(rows, dateCol, numCol) {
  if (!dateCol || !numCol) return null;
  const dates = rows.map((r) => toDate(r[dateCol])).filter(Boolean);
  if (dates.length < 2) return null;
  const granularity = inferGranularity(dates);
  const series = seriesByPeriod(rows, dateCol, numCol, granularity);
  if (series.length < 2) return null;
  const first = series[0], last = series[series.length - 1];
  const strongest = series.reduce((m, p) => (p.value > m.value ? p : m), series[0]);
  const weakest = series.reduce((m, p) => (p.value < m.value ? p : m), series[0]);
  const changePct = first.value !== 0 ? Math.round(((last.value - first.value) / Math.abs(first.value)) * 100) : null;
  return { series, granularity, first, last, strongest, weakest, changePct, up: changePct !== null ? changePct >= 0 : last.value >= first.value };
}

/* ---- full analysis pipeline ---- */

function analyzeDataset(rows, granularityOverride) {
  const columns = buildColumns(rows);
  const dateCol = columns.find((c) => c.type === "date");
  const moneyCol =
    columns.find((c) => c.type === "numeric" && /revenue|sales|profit|amount|income|total|price|cost|spend/i.test(c.name)) ||
    columns.find((c) => c.type === "numeric");
  const qtyCol = columns.find((c) => c.type === "numeric" && /qty|quantity|units|orders|impressions|clicks/i.test(c.name) && c.name !== moneyCol?.name);
  const catCol = columns.find((c) => c.type === "categorical") || columns.find((c) => c.type === "boolean");
  const secondNumeric = columns.find((c) => c.type === "numeric" && c.name !== moneyCol?.name && c.name !== qtyCol?.name);

  let granularity = granularityOverride;
  let dateRangeLabel = null;
  if (dateCol) {
    const dates = rows.map((r) => toDate(r[dateCol])).filter(Boolean);
    if (!granularity || granularity === "auto") granularity = inferGranularity(dates);
    if (dates.length) {
      const sorted = [...dates].sort((a, b) => a - b);
      dateRangeLabel = `${sorted[0].toLocaleDateString("en-US", { month: "short", day: "numeric", year: "numeric" })} – ${sorted[sorted.length - 1].toLocaleDateString("en-US", { month: "short", day: "numeric", year: "numeric" })}`;
    }
  }

  const kpis = [];
  kpis.push({ label: "Rows analyzed", value: rows.length.toLocaleString(), sub: `${columns.length} columns` });
  let trendInfo = null;
  let series = [];
  if (dateCol && moneyCol) {
    series = seriesByPeriod(rows, dateCol.name, moneyCol.name, granularity);
    if (series.length >= 2) {
      const a = series[series.length - 2].value, b = series[series.length - 1].value;
      const pct = a !== 0 ? Math.round(((b - a) / Math.abs(a)) * 1000) / 10 : null;
      const strongest = series.reduce((m, p) => (p.value > m.value ? p : m), series[0]);
      const weakest = series.reduce((m, p) => (p.value < m.value ? p : m), series[0]);
      trendInfo = { pct, up: pct !== null ? pct >= 0 : b >= a, strongest, weakest, first: series[0], last: series[series.length - 1] };
    }
  }
  if (moneyCol) {
    const sum = sumCol(rows, moneyCol.name);
    kpis.push({ label: `Total ${titleCase(moneyCol.name)}`, value: formatCurrency(sum), sub: "sum across all rows", trend: trendInfo ? { up: trendInfo.up, pct: trendInfo.pct } : null });
    kpis.push({ label: `Average ${titleCase(moneyCol.name)}`, value: formatCurrency(sum / (rows.length || 1)), sub: "per row" });
  }
  if (qtyCol) kpis.push({ label: `Total ${titleCase(qtyCol.name)}`, value: Math.round(sumCol(rows, qtyCol.name)).toLocaleString(), sub: "sum across all rows" });
  if (catCol && kpis.length < 4) {
    const counts = countByCategory(rows, catCol.name, 1000).filter((c) => c.name !== "Other").sort((a, b) => b.value - a.value);
    if (counts.length) {
      const top = counts[0];
      kpis.push({ label: `Top ${titleCase(catCol.name)}`, value: top.name, sub: `${Math.round((100 * top.value) / rows.length)}% of rows` });
    }
  }

  const charts = [];
  if (dateCol && moneyCol && series.length >= 2) charts.push({ type: "area", title: `${titleCase(moneyCol.name)} over time`, data: series, timeAware: true });
  if (catCol && moneyCol) {
    const data = aggByCategory(rows, catCol.name, moneyCol.name, "sum", 7);
    if (data.length >= 2) charts.push({ type: "bar", title: `${titleCase(moneyCol.name)} by ${titleCase(catCol.name)}`, data });
  }
  if (catCol) {
    const data = countByCategory(rows, catCol.name, 5);
    if (data.length >= 2 && data.length <= 6) charts.push({ type: "donut", title: `Distribution of ${titleCase(catCol.name)}`, data });
  }
  if (secondNumeric && moneyCol && charts.length < 4) {
    const points = rows.map((r) => ({ x: toNumber(r[moneyCol.name]), y: toNumber(r[secondNumeric.name]) })).filter((p) => p.x !== null && p.y !== null).slice(0, 300);
    if (points.length >= 8) charts.push({ type: "scatter", title: `${titleCase(moneyCol.name)} vs ${titleCase(secondNumeric.name)}`, data: points, xLabel: titleCase(moneyCol.name), yLabel: titleCase(secondNumeric.name) });
  }
  if (!dateCol && !catCol && moneyCol && charts.length < 2) {
    const vals = rows.map((r) => toNumber(r[moneyCol.name])).filter((v) => v !== null);
    if (vals.length >= 10) {
      const min = Math.min(...vals), max = Math.max(...vals);
      const bucketCount = 8; const size = (max - min) / bucketCount || 1;
      const buckets = Array.from({ length: bucketCount }, (_, i) => ({ name: formatMoney(min + i * size), value: 0 }));
      vals.forEach((v) => { const idx = Math.min(bucketCount - 1, Math.floor((v - min) / size)); buckets[idx].value++; });
      charts.push({ type: "bar", title: `Distribution of ${titleCase(moneyCol.name)}`, data: buckets });
    }
  }

  const insights = [];
  if (trendInfo && trendInfo.first && trendInfo.last) {
    const change = trendInfo.first.value !== 0 ? Math.round(((trendInfo.last.value - trendInfo.first.value) / Math.abs(trendInfo.first.value)) * 100) : null;
    if (change !== null && series.length >= 3) {
      insights.push({
        headline: change >= 0 ? `${titleCase(moneyCol.name)} is trending upward` : `${titleCase(moneyCol.name)} is trending downward`,
        body: `${titleCase(moneyCol.name)} ${change >= 0 ? "increased" : "decreased"} by about ${Math.abs(change)}% from ${trendInfo.first.month} to ${trendInfo.last.month}, with the strongest period being ${trendInfo.strongest.month}.`,
        metric: `${change >= 0 ? "+" : ""}${change}%`, tone: change >= 0 ? "positive" : "negative", chartTitle: `${titleCase(moneyCol.name)} over time`,
      });
    }
  }
  if (catCol && moneyCol) {
    const data = aggByCategory(rows, catCol.name, moneyCol.name, "sum", 1000).filter((d) => d.name !== "Other");
    const total = data.reduce((s, d) => s + d.value, 0);
    if (data.length && total > 0) {
      const top = [...data].sort((a, b) => b.value - a.value)[0];
      const pct = Math.round((100 * top.value) / total);
      insights.push({ headline: "One group leads the dataset", body: `${top.name} accounts for ${pct}% of total ${moneyCol.name.toLowerCase()}, making it the largest ${catCol.name.toLowerCase()} in this dataset.`, metric: `${pct}%`, tone: "neutral", chartTitle: `${titleCase(moneyCol.name)} by ${titleCase(catCol.name)}` });
      if (data.length > 2) {
        const avgData = aggByCategory(rows, catCol.name, moneyCol.name, "avg", 1000).filter((d) => d.name !== "Other");
        const lowestAvg = [...avgData].sort((a, b) => a.value - b.value)[0];
        if (lowestAvg) insights.push({ headline: `${titleCase(catCol.name)} "${lowestAvg.name}" is underperforming`, body: `${lowestAvg.name} has the lowest average ${moneyCol.name.toLowerCase()} among the ${titleCase(catCol.name).toLowerCase()} groups in this dataset.`, metric: formatCurrency(lowestAvg.value), tone: "warn" });
      }
    }
  }
  if (moneyCol) {
    const out = detectOutliers(rows, moneyCol.name);
    if (out.count > 0) insights.push({ headline: "A few values look unusual", body: `${out.count} row${out.count === 1 ? "" : "s"} in ${titleCase(moneyCol.name)} fall well outside the typical range. These may be legitimate, but are worth a second look.`, metric: `${out.count}`, tone: "warn" });
  }
  const dupCount = countDuplicates(rows);
  if (dupCount > 0) insights.push({ headline: "Some rows repeat", body: `${dupCount} row${dupCount === 1 ? "" : "s"} appear to be exact duplicates of another row.`, metric: `${dupCount}`, tone: "warn" });
  if (insights.length === 0) insights.push({ headline: "Dataset loaded", body: `${rows.length.toLocaleString()} rows across ${columns.length} columns were read successfully. Add a date or numeric column to unlock trend insights.`, metric: "", tone: "neutral" });

  let missing = 0;
  const totalCells = rows.length * columns.length;
  const missingByCol = {}; columns.forEach((c) => (missingByCol[c.name] = 0));
  for (const r of rows) for (const col of columns) if (isEmptyCell(r[col.name])) { missing++; missingByCol[col.name]++; }
  const flaggedColumns = columns.filter((c) => rows.length && missingByCol[c.name] / rows.length > 0.1);
  const quality = { completePct: totalCells ? Math.round((1 - missing / totalCells) * 1000) / 10 : 100, missing, duplicates: dupCount, flaggedCount: flaggedColumns.length, flaggedColumns: flaggedColumns.map((c) => c.name), missingByCol };

  return { columns, kpis: kpis.slice(0, 4), charts: charts.slice(0, 4), insights: insights.slice(0, 4), quality, dateCol, moneyCol, qtyCol, catCol, secondNumeric, granularity, dateRangeLabel, trendInfo, series };
}

/* ---- filters ---- */

function applyFilters(rows, filters) {
  if (!filters.length) return rows;
  return rows.filter((row) => filters.every((f) => {
    const raw = row[f.column];
    if (f.type === "numeric") {
      const n = toNumber(raw); if (n === null) return false;
      if (f.min !== "" && f.min !== undefined && n < parseFloat(f.min)) return false;
      if (f.max !== "" && f.max !== undefined && n > parseFloat(f.max)) return false;
      return true;
    }
    if (f.type === "date") {
      const d = toDate(raw); if (!d) return false;
      if (f.from && d < new Date(f.from)) return false;
      if (f.to && d > new Date(f.to + "T23:59:59")) return false;
      return true;
    }
    if (f.type === "categorical") { const key = isEmptyCell(raw) ? "Unspecified" : String(raw).trim(); return !f.values.length || f.values.includes(key); }
    if (f.type === "text") return String(raw ?? "").toLowerCase().includes(f.query.toLowerCase());
    return true;
  }));
}

/* ---- natural-language question engine ---- */

function buildSuggestedQuestions(cols) {
  const { dateCol, moneyCol, catCol } = cols;
  const qs = [];
  if (catCol && moneyCol) qs.push(`Which ${catCol.name.toLowerCase()} generated the most ${moneyCol.name.toLowerCase()}?`);
  if (dateCol && moneyCol) qs.push("What changed over time?");
  if (moneyCol) qs.push("What are the largest transactions?");
  if (catCol && moneyCol) qs.push(`Which ${catCol.name.toLowerCase()} has the lowest average ${moneyCol.name.toLowerCase()}?`);
  if (moneyCol) qs.push("Are there unusual values?");
  if (dateCol && moneyCol) qs.push("What was the strongest period?");
  return qs.slice(0, 6);
}
function answerQuestion(question, rows, analysis) {
  const q = question.toLowerCase();
  const { moneyCol, catCol, dateCol, columns, series, trendInfo } = analysis;
  const mentionedCol = columns.find((c) => q.includes(c.name.toLowerCase()));
  const numTarget = columns.find((c) => c.type === "numeric" && q.includes(c.name.toLowerCase())) || moneyCol;
  const catTarget = columns.find((c) => (c.type === "categorical" || c.type === "boolean") && q.includes(c.name.toLowerCase())) || catCol;
  const wantsAvg = /average|avg|mean/.test(q);
  const wantsLowest = /lowest|worst|least|smallest|underperform/.test(q);
  const wantsTopN = q.match(/top\s*(\d+)|(\d+)\s*(highest|largest|best)/);
  const wantsList = /which five|top 5|top five|list/.test(q) || (wantsTopN && parseInt(wantsTopN[1] || wantsTopN[2], 10) > 1);

  if (/unusual|outlier|anomal/.test(q)) {
    if (!numTarget) return { answer: "I can't answer that from this dataset.", detail: "There's no numeric column to check for unusual values." };
    const out = detectOutliers(rows, numTarget.name);
    if (out.count === 0) return { answer: `No strong outliers found in ${titleCase(numTarget.name)}.`, detail: "All values fall within a typical range." };
    return { answer: `${out.count} row${out.count === 1 ? "" : "s"} in ${titleCase(numTarget.name)} look like potential outliers.`, detail: `Values above ${formatCurrency(out.upper)} are unusually high compared to the rest of the dataset.`, metric: `${out.count}` };
  }
  if (/largest|biggest transactions?/.test(q) && !catTarget) {
    if (!numTarget) return { answer: "I can't answer that from this dataset.", detail: "There's no numeric column representing transaction values." };
    const top = [...rows].sort((a, b) => (toNumber(b[numTarget.name]) || 0) - (toNumber(a[numTarget.name]) || 0)).slice(0, 5);
    return { answer: `The largest ${numTarget.name.toLowerCase()} values are ${top.map((r) => formatCurrency(toNumber(r[numTarget.name]))).join(", ")}.`, detail: "Showing the top 5 rows by this metric." };
  }
  if (/time|trend|changed/.test(q)) {
    if (!dateCol || !series?.length) return { answer: "I can't answer that from this dataset.", detail: "The uploaded file doesn't contain a usable date column." };
    return { answer: `${titleCase(moneyCol?.name || "The metric")} ${trendInfo?.up ? "increased" : "decreased"} from ${series[0].month} to ${series[series.length - 1].month}.`, detail: trendInfo?.strongest ? `The strongest period was ${trendInfo.strongest.month}.` : "", chartData: series };
  }
  if (/strongest (month|period|week|quarter)|best (month|period)/.test(q)) {
    if (!series?.length) return { answer: "I can't answer that from this dataset.", detail: "There's no date field to determine a strongest period." };
    const strongest = series.reduce((m, p) => (p.value > m.value ? p : m), series[0]);
    return { answer: `${strongest.month} was the strongest period, with ${formatCurrency(strongest.value)} in ${titleCase(moneyCol?.name || "total")}.`, metric: formatCurrency(strongest.value), chartData: series };
  }
  if (catTarget && numTarget) {
    const agg = wantsAvg || wantsLowest ? "avg" : "sum";
    const data = aggByCategory(rows, catTarget.name, numTarget.name, agg, 1000).filter((d) => d.name !== "Other");
    if (!data.length) return { answer: "I can't answer that from this dataset.", detail: "Not enough data to group by that column." };
    const sorted = [...data].sort((a, b) => (wantsLowest ? a.value - b.value : b.value - a.value));
    if (wantsList) { const list = sorted.slice(0, 5); return { answer: `Top ${titleCase(catTarget.name)} by ${agg === "avg" ? "average" : "total"} ${titleCase(numTarget.name)}: ${list.map((d) => d.name).join(", ")}.`, chartData: list }; }
    const best = sorted[0];
    return { answer: `${best.name} has the ${wantsLowest ? "lowest" : "highest"} ${agg === "avg" ? "average" : "total"} ${titleCase(numTarget.name)} at ${formatCurrency(best.value)}.`, metric: formatCurrency(best.value), chartData: sorted.slice(0, 7) };
  }
  if (mentionedCol) return { answer: "I can't answer that from this dataset.", detail: `"${titleCase(mentionedCol.name)}" was found, but this question needs a numeric or category pairing I can't determine yet.` };
  return { answer: "I can't answer that from this dataset.", detail: "The uploaded file doesn't contain a column that matches what you're asking about." };
}

/* ----------------------------------------------------------------------- */
/*  BUSINESS REPORT ENGINE                                                  */
/* ----------------------------------------------------------------------- */

const REPORT_STAGES = ["Reviewing your data…", "Finding the important numbers…", "Comparing trends and segments…", "Writing the report…", "Preparing your report…"];
const FOCUS_OPTIONS = ["Growth", "Profitability", "Sales", "Costs", "Customers", "Operations", "Marketing", "Trends", "Data Quality", "Overall performance"];

function detectReportTypes(columns) {
  const names = columns.map((c) => c.name.toLowerCase());
  const has = (arr) => arr.some((k) => names.some((n) => n.includes(k)));
  const types = [];
  if (has(["revenue", "sales", "order", "product"])) types.push("Sales Performance");
  if (has(["spend", "click", "impression", "conversion", "campaign", "channel"])) types.push("Marketing Performance");
  if (has(["expense"]) && has(["revenue", "profit"])) types.push("Financial Performance");
  if (has(["status", "department", "operations", "tenure"])) types.push("Operations Performance");
  if (has(["customer"])) types.push("Customer Performance");
  types.push("Executive Summary");
  types.push("Custom Report");
  return [...new Set(types)];
}

function buildBusinessReport({ rows, analysis, config, fileMeta, customCharts, filtersActive }) {
  const colByName = (n) => analysis.columns.find((c) => c.name === n);
  const selectedMetrics = config.selected.metrics.map(colByName).filter(Boolean);
  const selectedDimensions = config.selected.dimensions.map(colByName).filter(Boolean);
  const selectedDates = config.selected.dates.map(colByName).filter(Boolean);
  const primaryMetric = selectedMetrics[0] || analysis.moneyCol;
  const secondaryMetric = selectedMetrics[1];
  const primaryDate = selectedDates[0] || analysis.dateCol;

  const trend = primaryDate && primaryMetric ? computeTrend(rows, primaryDate.name, primaryMetric.name) : null;

  // KPIs
  const kpis = [];
  kpis.push({ label: "Rows analyzed", value: rows.length.toLocaleString() });
  selectedMetrics.slice(0, 3).forEach((m) => {
    const sum = sumCol(rows, m.name);
    kpis.push({ label: `Total ${titleCase(m.name)}`, value: formatCurrency(sum) });
    kpis.push({ label: `Average ${titleCase(m.name)}`, value: formatCurrency(sum / (rows.length || 1)) });
  });
  if (trend && trend.changePct !== null) kpis.push({ label: "Growth Rate", value: `${trend.changePct >= 0 ? "+" : ""}${trend.changePct}%` });

  // Segments
  const segments = selectedDimensions.slice(0, 3).map((dim) => {
    const sumData = primaryMetric ? aggByCategory(rows, dim.name, primaryMetric.name, "sum", 1000).filter((d) => d.name !== "Other") : [];
    const avgData = primaryMetric ? aggByCategory(rows, dim.name, primaryMetric.name, "avg", 1000).filter((d) => d.name !== "Other") : [];
    const total = sumData.reduce((s, d) => s + d.value, 0);
    const top = [...sumData].sort((a, b) => b.value - a.value)[0];
    const bottomAvg = [...avgData].sort((a, b) => a.value - b.value)[0];
    return {
      dimension: dim.name,
      title: `${titleCase(dim.name)} Performance`,
      top, bottom: bottomAvg,
      contributionPct: top && total ? Math.round((100 * top.value) / total) : null,
      data: sumData.slice(0, 7),
    };
  }).filter((s) => s.data.length >= 2);

  const outliers = primaryMetric ? detectOutliers(rows, primaryMetric.name) : { count: 0 };
  const dupCount = countDuplicates(rows);

  // Key findings
  const keyFindings = [];
  if (segments[0]?.top && segments[0].contributionPct !== null) {
    keyFindings.push({ title: "Revenue concentration", body: `${segments[0].top.name} accounts for ${segments[0].contributionPct}% of total ${primaryMetric?.name.toLowerCase()}.` });
  }
  if (segments[0]?.top) keyFindings.push({ title: `Strongest ${titleCase(segments[0].dimension)}`, body: `${segments[0].top.name} generated the highest total ${primaryMetric?.name.toLowerCase()} among the ${titleCase(segments[0].dimension).toLowerCase()} groups analyzed.` });
  if (segments[0]?.bottom) keyFindings.push({ title: "Performance concern", body: `${segments[0].bottom.name} has the lowest average ${primaryMetric?.name.toLowerCase()} among the selected ${titleCase(segments[0].dimension).toLowerCase()} groups.` });
  if (outliers.count > 0) keyFindings.push({ title: "Unusual values", body: `${outliers.count} row${outliers.count === 1 ? "" : "s"} fall significantly outside the typical ${primaryMetric?.name.toLowerCase()} range.` });
  if (trend) keyFindings.push({ title: trend.up ? `${titleCase(primaryMetric.name)} trending upward` : `${titleCase(primaryMetric.name)} trending downward`, body: `${titleCase(primaryMetric.name)} ${trend.up ? "increased" : "decreased"} from ${trend.first.month} to ${trend.last.month}, with the strongest period at ${trend.strongest.month} and the weakest at ${trend.weakest.month}.` });

  // Areas to watch
  const areasToWatch = [];
  if (trend && !trend.up) areasToWatch.push(`${titleCase(primaryMetric.name)} declined from ${trend.first.month} to ${trend.last.month}.`);
  if (segments[0]?.contributionPct && segments[0].contributionPct > 50) areasToWatch.push(`${segments[0].top.name} represents more than half of total ${primaryMetric?.name.toLowerCase()}, which is a concentration worth monitoring.`);
  if (outliers.count > 0) areasToWatch.push(`${outliers.count} potential outlier${outliers.count === 1 ? "" : "s"} in ${titleCase(primaryMetric?.name || "")} may distort totals if included in forecasting.`);
  if (analysis.quality.flaggedColumns.length > 0) areasToWatch.push(`${analysis.quality.flaggedColumns.map(titleCase).join(", ")} contain a notable share of missing values.`);
  if (dupCount > 0) areasToWatch.push(`${dupCount} duplicate row${dupCount === 1 ? "" : "s"} were found in the dataset.`);

  // Recommendations
  const recommendations = [];
  if (outliers.count > 0) recommendations.push(`Review the ${outliers.count} unusually large ${primaryMetric?.name.toLowerCase()} value${outliers.count === 1 ? "" : "s"} before using totals for forecasting.`);
  if (trend && !trend.up) recommendations.push(`Investigate the decline in ${primaryMetric?.name.toLowerCase()} beginning around ${trend.weakest.month}.`);
  if (segments[0]?.bottom) recommendations.push(`Review ${segments[0].bottom.name} to understand whether its lower average ${primaryMetric?.name.toLowerCase()} is driven by volume or by value.`);
  if (dupCount > 0) recommendations.push(`Remove or verify the ${dupCount} duplicate row${dupCount === 1 ? "" : "s"} before sharing this data further.`);
  if (analysis.quality.flaggedColumns.length > 0) recommendations.push(`Fill in missing values for ${analysis.quality.flaggedColumns.map(titleCase).join(", ")} to improve completeness.`);

  // Executive summary
  const parts = [];
  if (primaryMetric) parts.push(`${titleCase(primaryMetric.name)} reached ${formatCurrency(sumCol(rows, primaryMetric.name))} across ${rows.length.toLocaleString()} rows.`);
  if (segments[0]?.top) parts.push(`${segments[0].top.name} generated the largest share of ${primaryMetric?.name.toLowerCase()}${segments[0].contributionPct ? ` at ${segments[0].contributionPct}%` : ""}.`);
  if (segments[1]?.top) parts.push(`${segments[1].top.name} led among ${titleCase(segments[1].dimension).toLowerCase()} groups.`);
  if (trend) parts.push(`${titleCase(primaryMetric.name)} ${trend.up ? "increased steadily" : "declined"} over the analyzed period, with the strongest period at ${trend.strongest.month}.`);
  if (outliers.count > 0) parts.push(`${outliers.count} unusually large transaction${outliers.count === 1 ? " was" : "s were"} identified for review.`);
  const executiveSummary = parts.length ? parts.join(" ") : `${rows.length.toLocaleString()} rows across ${analysis.columns.length} columns were analyzed. Select a metric or dimension to unlock deeper findings.`;

  const includedCustomCharts = config.includeCustomCharts ? customCharts.filter((c) => config.includedChartIds.includes(c.id)) : [];

  const reportTitle = config.type === "Custom Report" ? "Custom Report" : `${config.type}${config.type.endsWith("Report") ? "" : " Report"}`;

  return {
    id: `report-${Date.now()}`,
    title: reportTitle,
    subtitle: `Based on ${fileMeta?.name || "your dataset"}`,
    meta: {
      dateGenerated: new Date().toLocaleDateString("en-US", { month: "long", day: "numeric", year: "numeric" }),
      rows: rows.length,
      columns: selectedMetrics.length + selectedDimensions.length + selectedDates.length,
      metrics: selectedMetrics.map((c) => c.name),
      dimensions: selectedDimensions.map((c) => c.name),
      filtersActive,
      focus: config.focus,
      context: config.context,
    },
    executiveSummary, kpis, trend, segments, keyFindings, areasToWatch, quality: analysis.quality,
    recommendations, charts: analysis.charts.slice(0, 2), customCharts: includedCustomCharts,
  };
}

function buildReportCSV(report) {
  const lines = []; const esc = (v) => `"${String(v).replace(/"/g, '""')}"`;
  lines.push("Section,Field,Value");
  lines.push(`Report,Title,${esc(report.title)}`);
  lines.push(`Report,Generated,${esc(report.meta.dateGenerated)}`);
  lines.push(`Report,Rows,${report.meta.rows}`);
  lines.push(`Summary,Executive Summary,${esc(report.executiveSummary)}`);
  report.kpis.forEach((k) => lines.push(`KPIs,${esc(k.label)},${esc(k.value)}`));
  report.keyFindings.forEach((f) => lines.push(`Key Findings,${esc(f.title)},${esc(f.body)}`));
  report.areasToWatch.forEach((a, i) => lines.push(`Areas to Watch,Item ${i + 1},${esc(a)}`));
  report.recommendations.forEach((r, i) => lines.push(`Suggested Actions,Action ${i + 1},${esc(r)}`));
  lines.push(`Data Quality,Complete,${report.quality.completePct}%`);
  lines.push(`Data Quality,Missing values,${report.quality.missing}`);
  lines.push(`Data Quality,Duplicate rows,${report.quality.duplicates}`);
  return lines.join("\n");
}

/* ----------------------------------------------------------------------- */
/*  CUSTOM CHART BUILDER ENGINE                                             */
/* ----------------------------------------------------------------------- */

const CHART_TYPE_OPTIONS = [
  { id: "bar", label: "Bar" }, { id: "hbar", label: "Horizontal Bar" }, { id: "line", label: "Line" },
  { id: "area", label: "Area" }, { id: "scatter", label: "Scatter" }, { id: "donut", label: "Donut" },
  { id: "histogram", label: "Histogram" }, { id: "table", label: "Table" },
];
const AGG_LABELS = { sum: "Sum", avg: "Average", count: "Count", min: "Minimum", max: "Maximum" };

function suggestChartType(xType, yType) {
  if (xType === "date") return "line";
  if (xType === "categorical" || xType === "boolean") return yType ? "bar" : "donut";
  if (xType === "numeric" && yType === "numeric") return "scatter";
  return "bar";
}
function validAggsFor(yColType) {
  if (!yColType) return ["count"];
  if (yColType === "numeric") return ["sum", "avg", "count", "min", "max"];
  return ["count"];
}
function validateChartConfig(cfg, columns) {
  const xCol = columns.find((c) => c.name === cfg.xCol);
  const yCol = columns.find((c) => c.name === cfg.yCol);
  if (["bar", "hbar", "donut"].includes(cfg.chartType)) {
    if (!xCol || !["categorical", "boolean", "date"].includes(xCol.type)) return "This chart needs a category or date column on the X-axis.";
    if (cfg.chartType !== "donut" && !yCol) return "Choose a metric to continue.";
  }
  if (["line", "area"].includes(cfg.chartType)) {
    if (!xCol || xCol.type !== "date") return "A line or area chart needs a date field on the X-axis.";
    if (!yCol) return "Choose a metric to continue.";
  }
  if (cfg.chartType === "scatter") {
    if (!xCol || !yCol || xCol.type !== "numeric" || yCol.type !== "numeric" || xCol.name === yCol.name) return "A scatter plot needs two different numeric columns.";
  }
  if (cfg.chartType === "histogram") {
    if (!xCol || xCol.type !== "numeric") return "A histogram needs a numeric column.";
  }
  if (cfg.chartType === "table" && !xCol) return "Choose at least one column to continue.";
  return null;
}
function computeCustomChart(cfg, rows, columns) {
  const xCol = columns.find((c) => c.name === cfg.xCol);
  const yCol = columns.find((c) => c.name === cfg.yCol);
  const limit = cfg.limit === "all" ? "all" : parseInt(cfg.limit, 10);
  let data = [];
  if (["bar", "hbar"].includes(cfg.chartType)) data = aggregateByColumn(rows, xCol?.name, yCol?.name, cfg.agg, limit);
  else if (cfg.chartType === "donut") data = yCol ? aggregateByColumn(rows, xCol?.name, yCol.name, cfg.agg, limit === "all" ? "all" : Math.min(limit, 6)) : countByCategory(rows, xCol?.name, limit === "all" ? 1000 : Math.min(limit, 6));
  else if (["line", "area"].includes(cfg.chartType)) {
    const dates = rows.map((r) => toDate(r[xCol.name])).filter(Boolean);
    data = seriesByPeriod(rows, xCol.name, yCol.name, inferGranularity(dates)).map((d) => ({ name: d.month, value: d.value }));
  } else if (cfg.chartType === "scatter") {
    data = rows.map((r) => ({ x: toNumber(r[xCol.name]), y: toNumber(r[yCol.name]) })).filter((p) => p.x !== null && p.y !== null).slice(0, 400);
  } else if (cfg.chartType === "histogram") {
    const vals = rows.map((r) => toNumber(r[xCol.name])).filter((v) => v !== null);
    if (vals.length) {
      const min = Math.min(...vals), max = Math.max(...vals);
      const bucketCount = 8; const size = (max - min) / bucketCount || 1;
      const buckets = Array.from({ length: bucketCount }, (_, i) => ({ name: formatMoney(min + i * size), value: 0 }));
      vals.forEach((v) => { const idx = Math.min(bucketCount - 1, Math.floor((v - min) / size)); buckets[idx].value++; });
      data = buckets;
    }
  } else if (cfg.chartType === "table") {
    const sorted = yCol ? [...rows].sort((a, b) => (toNumber(b[yCol.name]) || 0) - (toNumber(a[yCol.name]) || 0)) : rows;
    data = sorted.slice(0, limit === "all" ? 25 : limit);
  }
  if (["bar", "hbar", "donut"].includes(cfg.chartType) && cfg.sort === "asc") data = [...data].sort((a, b) => a.value - b.value);
  return { type: cfg.chartType === "hbar" ? "hbar" : cfg.chartType, title: cfg.title, data, xLabel: xCol ? titleCase(xCol.name) : "", yLabel: yCol ? titleCase(yCol.name) : "", xColName: xCol?.name, yColName: yCol?.name };
}
function autoTitle(cfg, columns) {
  const xCol = columns.find((c) => c.name === cfg.xCol);
  const yCol = columns.find((c) => c.name === cfg.yCol);
  if (cfg.chartType === "histogram") return xCol ? `Distribution of ${titleCase(xCol.name)}` : "Distribution";
  if (cfg.chartType === "scatter") return xCol && yCol ? `${titleCase(xCol.name)} vs ${titleCase(yCol.name)}` : "Comparison";
  if (cfg.chartType === "donut") return xCol ? `Distribution of ${titleCase(xCol.name)}` : "Distribution";
  if (yCol && xCol) return `${AGG_LABELS[cfg.agg] || ""} ${titleCase(yCol.name)} by ${titleCase(xCol.name)}`.replace(/^ /, "");
  return "Custom chart";
}

/* ----------------------------------------------------------------------- */
/*  SAMPLE DATA                                                             */
/* ----------------------------------------------------------------------- */

function rnd(min, max) { return min + Math.random() * (max - min); }
function pick(arr) { return arr[Math.floor(Math.random() * arr.length)]; }

function buildEcommerceData() {
  const categories = ["Electronics", "Home & Kitchen", "Apparel", "Sporting Goods", "Beauty", "Office Supplies"];
  const regions = ["North", "South", "East", "West"];
  const rows = []; let id = 1000;
  for (let m = 0; m < 9; m++) {
    const n = 22 + Math.floor(Math.random() * 10);
    for (let i = 0; i < n; i++) {
      const day = 1 + Math.floor(Math.random() * 27);
      const cat = pick(categories); const region = pick(regions);
      const base = { Electronics: 220, "Home & Kitchen": 90, Apparel: 55, "Sporting Goods": 75, Beauty: 40, "Office Supplies": 30 }[cat];
      const seasonal = 1 + m * 0.045;
      let revenue = Math.round(base * seasonal * (0.6 + Math.random() * 0.9));
      if (Math.random() < 0.012) revenue *= 9;
      const qty = Math.max(1, Math.round(revenue / (base * 0.5)));
      const cost = Math.round(revenue * rnd(0.45, 0.65));
      rows.push({ "Order ID": "ORD-" + id++, "Order Date": new Date(2026, m, day).toISOString().slice(0, 10), Category: cat, Region: region, Quantity: qty, Revenue: revenue, Cost: cost, Profit: revenue - cost });
    }
  }
  rows[3] = { ...rows[3], Region: "" };
  rows.push({ ...rows[5] });
  return rows;
}
function buildMarketingData() {
  const campaigns = ["Spring Launch", "Retargeting", "Brand Awareness", "Holiday Push", "Search Always-On"];
  const channels = ["Paid Search", "Paid Social", "Email", "Display", "Affiliate"];
  const rows = [];
  for (let m = 0; m < 7; m++) for (let i = 0; i < 26; i++) {
    const day = 1 + Math.floor(Math.random() * 27);
    const impressions = Math.round(rnd(4000, 60000));
    const clicks = Math.round(impressions * rnd(0.008, 0.045));
    const spend = Math.round(clicks * rnd(0.6, 2.4));
    const conversions = Math.round(clicks * rnd(0.02, 0.12));
    rows.push({ Campaign: pick(campaigns), Channel: pick(channels), Date: new Date(2026, m, day).toISOString().slice(0, 10), Impressions: impressions, Clicks: clicks, Spend: spend, Conversions: conversions, "Conversion Rate": clicks ? Math.round((conversions / clicks) * 1000) / 10 : 0 });
  }
  return rows;
}
function buildFinanceData() {
  const departments = ["Sales", "Engineering", "Marketing", "Operations", "Support"];
  const categories = ["Payroll", "Software", "Travel", "Facilities", "Marketing Spend"];
  const rows = [];
  for (let m = 0; m < 12; m++) for (let i = 0; i < 10; i++) {
    const revenue = Math.round(rnd(30000, 90000) * (1 + m * 0.02));
    const expenses = Math.round(revenue * rnd(0.55, 0.85));
    rows.push({ Date: new Date(2025, m, 1 + Math.floor(Math.random() * 27)).toISOString().slice(0, 10), Department: pick(departments), Category: pick(categories), Revenue: revenue, Expenses: expenses, Profit: revenue - expenses });
  }
  return rows;
}
function buildHRData() {
  const departments = ["Engineering", "Sales", "Marketing", "Support", "Operations", "Finance"];
  const roles = ["Individual Contributor", "Manager", "Senior Manager", "Director"];
  const locations = ["Remote", "New York", "Austin", "London", "Bengaluru"];
  const statuses = ["Active", "Active", "Active", "Inactive"];
  const rows = [];
  for (let i = 0; i < 180; i++) {
    const role = pick(roles);
    const baseSalary = { "Individual Contributor": 78000, Manager: 108000, "Senior Manager": 138000, Director: 172000 }[role];
    rows.push({ "Employee ID": "EMP-" + (2000 + i), Department: pick(departments), Role: role, Location: pick(locations), Salary: Math.round(baseSalary * rnd(0.85, 1.2)), "Tenure (Years)": Math.round(rnd(0.2, 9) * 10) / 10, Performance: Math.round(rnd(2.5, 5) * 10) / 10, Status: pick(statuses) });
  }
  return rows;
}
const SAMPLE_BUILDERS = { ecommerce: buildEcommerceData, marketing: buildMarketingData, finance: buildFinanceData, hr: buildHRData };
const SAMPLE_META = {
  ecommerce: { name: "ecommerce_sales.csv", label: "E-commerce", blurb: "Explore sales, products and regional performance." },
  marketing: { name: "marketing_campaigns.csv", label: "Marketing", blurb: "See which campaigns are driving results." },
  finance: { name: "finance_monthly.csv", label: "Finance", blurb: "Track revenue, costs and profitability." },
  hr: { name: "hr_workforce.csv", label: "HR", blurb: "Explore workforce and compensation patterns." },
};

/* ----------------------------------------------------------------------- */
/*  EXPORT HELPERS                                                          */
/* ----------------------------------------------------------------------- */

function downloadText(filename, text, mime = "text/csv") {
  const blob = new Blob([text], { type: mime + ";charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a"); a.href = url; a.download = filename;
  document.body.appendChild(a); a.click(); document.body.removeChild(a); URL.revokeObjectURL(url);
}
function buildSummaryCSV(fileMeta, rows, analysis) {
  const lines = []; const esc = (v) => `"${String(v).replace(/"/g, '""')}"`;
  lines.push("Section,Field,Value");
  lines.push(`Dataset,File name,${esc(fileMeta?.name || "")}`);
  lines.push(`Dataset,Row count,${rows.length}`);
  lines.push(`Dataset,Column count,${analysis.columns.length}`);
  analysis.columns.forEach((c) => lines.push(`Columns,${esc(c.name)},${c.type}`));
  analysis.kpis.forEach((k) => lines.push(`KPIs,${esc(k.label)},${esc(k.value)}`));
  lines.push(`Data quality,Complete,${analysis.quality.completePct}%`);
  lines.push(`Data quality,Missing values,${analysis.quality.missing}`);
  lines.push(`Data quality,Duplicate rows,${analysis.quality.duplicates}`);
  lines.push(`Data quality,Columns needing review,${esc(analysis.quality.flaggedColumns.join("; "))}`);
  analysis.insights.forEach((ins) => lines.push(`Insights,${esc(ins.headline)},${esc(ins.body)}`));
  return lines.join("\n");
}

/* ----------------------------------------------------------------------- */
/*  SMALL UI PRIMITIVES                                                     */
/* ----------------------------------------------------------------------- */

const CHART_COLORS = ["#2C4BFF", "#8FA1FF", "#1E8E5A", "#B8720A", "#D6483F", "#5A5F6B"];

function KPICard({ kpi }) {
  return (
    <div className="dw-card dw-rise" style={{ padding: "18px 18px 16px" }}>
      <div className="dw-eyebrow">{kpi.label}</div>
      <div className="dw-mono dw-display" style={{ fontSize: 26, marginTop: 8 }}>{kpi.value}</div>
      <div className="flex items-center gap-2" style={{ marginTop: 6 }}>
        <span className="dw-ink3" style={{ fontSize: 12 }}>{kpi.sub}</span>
        {kpi.trend && kpi.trend.pct !== null && (
          <span className={kpi.trend.up ? "dw-positive" : "dw-negative"} style={{ fontSize: 12, fontWeight: 700, display: "inline-flex", alignItems: "center", gap: 2 }}>
            {kpi.trend.up ? <TrendingUp size={12} /> : <TrendingDown size={12} />}{Math.abs(kpi.trend.pct)}%
          </span>
        )}
      </div>
    </div>
  );
}

function TableChartCard({ chart }) {
  const cols = chart.data.length ? Object.keys(chart.data[0]).slice(0, 5) : [];
  return (
    <div className="dw-scrollbar" style={{ overflowX: "auto" }}>
      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
        <thead><tr>{cols.map((c) => <th key={c} style={{ textAlign: "left", padding: "6px 10px", borderBottom: "1px solid var(--line)", fontWeight: 650, whiteSpace: "nowrap" }}>{titleCase(c)}</th>)}</tr></thead>
        <tbody>
          {chart.data.map((row, i) => (
            <tr key={i} style={{ borderBottom: "1px solid var(--line-2)" }}>
              {cols.map((c) => <td key={c} style={{ padding: "6px 10px", whiteSpace: "nowrap" }}>{isEmptyCell(row[c]) ? "—" : String(row[c])}</td>)}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function ChartCard({ chart, granularity, onGranularityChange, showGranularity, custom, onEdit, onRemove }) {
  return (
    <div className="dw-card dw-rise" style={{ padding: 18 }}>
      <div className="flex items-center justify-between flex-wrap gap-2" style={{ marginBottom: 14 }}>
        <div style={{ fontWeight: 650, fontSize: 14 }}>{chart.title}</div>
        <div className="flex items-center gap-2 dw-noprint">
          {showGranularity && chart.timeAware && (
            <div className="dw-seg">{["day", "week", "month", "quarter"].map((g) => <button key={g} aria-pressed={granularity === g} onClick={() => onGranularityChange(g)}>{titleCase(g)}</button>)}</div>
          )}
          {custom && (
            <div className="flex items-center gap-1">
              <button onClick={onEdit} className="dw-focus" title="Edit chart" style={{ background: "none", border: "1px solid var(--line)", borderRadius: 6, padding: 4, cursor: "pointer", display: "flex" }}><PenSquare size={12} className="dw-ink2" /></button>
              <button onClick={onRemove} className="dw-focus" title="Remove chart" style={{ background: "none", border: "1px solid var(--line)", borderRadius: 6, padding: 4, cursor: "pointer", display: "flex" }}><Trash2 size={12} className="dw-negative" /></button>
            </div>
          )}
        </div>
      </div>
      {chart.type === "table" ? <TableChartCard chart={chart} /> : (
        <div style={{ width: "100%", height: 220 }}>
          <ResponsiveContainer>
            {chart.type === "area" ? (
              <AreaChart data={chart.data} margin={{ top: 4, right: 8, left: -18, bottom: 0 }}>
                <defs><linearGradient id="dwArea" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stopColor="#2C4BFF" stopOpacity={0.28} /><stop offset="100%" stopColor="#2C4BFF" stopOpacity={0.02} /></linearGradient></defs>
                <CartesianGrid stroke="var(--line-2)" vertical={false} />
                <XAxis dataKey={chart.data[0]?.month !== undefined ? "month" : "name"} tick={{ fontSize: 11, fill: "var(--ink-3)" }} axisLine={{ stroke: "var(--line)" }} tickLine={false} />
                <YAxis tick={{ fontSize: 11, fill: "var(--ink-3)" }} axisLine={false} tickLine={false} width={40} />
                <Tooltip contentStyle={{ borderRadius: 8, border: "1px solid var(--line)", fontSize: 12 }} />
                <Area type="monotone" dataKey="value" stroke="#2C4BFF" strokeWidth={2.5} fill="url(#dwArea)" dot={{ r: 3, fill: "#2C4BFF" }} activeDot={{ r: 5 }} />
              </AreaChart>
            ) : chart.type === "line" ? (
              <LineChart data={chart.data} margin={{ top: 4, right: 8, left: -18, bottom: 0 }}>
                <CartesianGrid stroke="var(--line-2)" vertical={false} />
                <XAxis dataKey="name" tick={{ fontSize: 11, fill: "var(--ink-3)" }} axisLine={{ stroke: "var(--line)" }} tickLine={false} />
                <YAxis tick={{ fontSize: 11, fill: "var(--ink-3)" }} axisLine={false} tickLine={false} width={40} />
                <Tooltip contentStyle={{ borderRadius: 8, border: "1px solid var(--line)", fontSize: 12 }} />
                <Line type="monotone" dataKey="value" stroke="#2C4BFF" strokeWidth={2.5} dot={{ r: 3, fill: "#2C4BFF" }} activeDot={{ r: 5 }} />
              </LineChart>
            ) : chart.type === "hbar" ? (
              <BarChart data={chart.data} layout="vertical" margin={{ top: 4, right: 16, left: 0, bottom: 0 }}>
                <CartesianGrid stroke="var(--line-2)" horizontal={false} />
                <XAxis type="number" tick={{ fontSize: 11, fill: "var(--ink-3)" }} axisLine={{ stroke: "var(--line)" }} tickLine={false} />
                <YAxis type="category" dataKey="name" tick={{ fontSize: 10.5, fill: "var(--ink-3)" }} axisLine={false} tickLine={false} width={92} />
                <Tooltip contentStyle={{ borderRadius: 8, border: "1px solid var(--line)", fontSize: 12 }} />
                <Bar dataKey="value" fill="#2C4BFF" radius={[0, 4, 4, 0]} />
              </BarChart>
            ) : chart.type === "bar" ? (
              <BarChart data={chart.data} margin={{ top: 4, right: 8, left: -18, bottom: 0 }}>
                <CartesianGrid stroke="var(--line-2)" vertical={false} />
                <XAxis dataKey="name" tick={{ fontSize: 10, fill: "var(--ink-3)" }} axisLine={{ stroke: "var(--line)" }} tickLine={false} interval={0} angle={-14} textAnchor="end" height={46} />
                <YAxis tick={{ fontSize: 11, fill: "var(--ink-3)" }} axisLine={false} tickLine={false} width={40} />
                <Tooltip contentStyle={{ borderRadius: 8, border: "1px solid var(--line)", fontSize: 12 }} />
                <Bar dataKey="value" fill="#2C4BFF" radius={[4, 4, 0, 0]} />
              </BarChart>
            ) : chart.type === "scatter" ? (
              <ScatterChart margin={{ top: 4, right: 8, left: -18, bottom: 0 }}>
                <CartesianGrid stroke="var(--line-2)" />
                <XAxis dataKey="x" name={chart.xLabel} tick={{ fontSize: 10, fill: "var(--ink-3)" }} axisLine={{ stroke: "var(--line)" }} tickLine={false} />
                <YAxis dataKey="y" name={chart.yLabel} tick={{ fontSize: 10, fill: "var(--ink-3)" }} axisLine={false} tickLine={false} width={40} />
                <Tooltip cursor={{ strokeDasharray: "3 3" }} contentStyle={{ borderRadius: 8, border: "1px solid var(--line)", fontSize: 12 }} />
                <Scatter data={chart.data} fill="#2C4BFF" fillOpacity={0.65} />
              </ScatterChart>
            ) : (
              <PieChart>
                <Tooltip contentStyle={{ borderRadius: 8, border: "1px solid var(--line)", fontSize: 12 }} />
                <Pie data={chart.data} dataKey="value" nameKey="name" innerRadius={52} outerRadius={80} paddingAngle={2}>
                  {chart.data.map((_, i) => <Cell key={i} fill={CHART_COLORS[i % CHART_COLORS.length]} />)}
                </Pie>
              </PieChart>
            )}
          </ResponsiveContainer>
        </div>
      )}
      {chart.type === "donut" && (
        <div className="flex flex-wrap gap-x-4 gap-y-1" style={{ marginTop: 10 }}>
          {chart.data.map((d, i) => <div key={i} className="flex items-center gap-1.5" style={{ fontSize: 11 }}><span style={{ width: 8, height: 8, borderRadius: 2, background: CHART_COLORS[i % CHART_COLORS.length], display: "inline-block" }} /><span className="dw-ink2">{d.name}</span></div>)}
        </div>
      )}
    </div>
  );
}

const TONE_STYLES = { positive: { bg: "var(--positive-soft)", fg: "var(--positive)" }, negative: { bg: "var(--negative-soft)", fg: "var(--negative)" }, warn: { bg: "var(--warn-soft)", fg: "var(--warn)" }, neutral: { bg: "var(--accent-soft)", fg: "var(--accent)" } };
function InsightCard({ insight, onView }) {
  const tone = TONE_STYLES[insight.tone] || TONE_STYLES.neutral;
  return (
    <div className="dw-card dw-rise" style={{ padding: 18 }}>
      <div className="flex items-start justify-between gap-3">
        <div style={{ fontWeight: 650, fontSize: 14.5 }}>{insight.headline}</div>
        {insight.metric && <span className="dw-mono" style={{ background: tone.bg, color: tone.fg, fontSize: 12, fontWeight: 700, padding: "2px 8px", borderRadius: 6, whiteSpace: "nowrap" }}>{insight.metric}</span>}
      </div>
      <p className="dw-ink2" style={{ fontSize: 13.5, marginTop: 8, lineHeight: 1.55 }}>{insight.body}</p>
      {insight.chartTitle && <button onClick={() => onView(insight.chartTitle)} className="dw-focus dw-noprint" style={{ marginTop: 10, background: "none", border: "none", cursor: "pointer", color: "var(--accent)", fontSize: 12.5, fontWeight: 600, display: "inline-flex", alignItems: "center", gap: 4, padding: 0 }}>View on chart <ArrowRight size={12} /></button>}
    </div>
  );
}

/* ----------------------------------------------------------------------- */
/*  FILTER BAR                                                              */
/* ----------------------------------------------------------------------- */

function FilterPopover({ column, onAdd, onClose, rows }) {
  const [state, setState] = useState(() => {
    if (column.type === "numeric") return { min: "", max: "" };
    if (column.type === "date") return { from: "", to: "" };
    if (column.type === "text" || column.type === "identifier") return { query: "" };
    return { values: [] };
  });
  const options = useMemo(() => (column.type !== "categorical" && column.type !== "boolean") ? [] : countByCategory(rows, column.name, 20).map((c) => c.name), [rows, column]);
  const submit = () => {
    if (column.type === "numeric") onAdd({ column: column.name, type: "numeric", ...state });
    else if (column.type === "date") onAdd({ column: column.name, type: "date", ...state });
    else if (column.type === "categorical" || column.type === "boolean") onAdd({ column: column.name, type: "categorical", values: state.values });
    else onAdd({ column: column.name, type: "text", query: state.query });
    onClose();
  };
  return (
    <div className="dw-card" style={{ position: "absolute", top: "calc(100% + 6px)", left: 0, zIndex: 20, padding: 14, width: 240 }}>
      <div style={{ fontWeight: 650, fontSize: 13, marginBottom: 10 }}>{titleCase(column.name)}</div>
      {column.type === "numeric" && <div className="flex items-center gap-2"><input placeholder="Min" value={state.min} onChange={(e) => setState((s) => ({ ...s, min: e.target.value }))} className="dw-border dw-focus" style={{ width: "50%", padding: "6px 8px", borderRadius: 6, fontSize: 12.5 }} /><input placeholder="Max" value={state.max} onChange={(e) => setState((s) => ({ ...s, max: e.target.value }))} className="dw-border dw-focus" style={{ width: "50%", padding: "6px 8px", borderRadius: 6, fontSize: 12.5 }} /></div>}
      {column.type === "date" && <div className="flex flex-col gap-2"><input type="date" value={state.from} onChange={(e) => setState((s) => ({ ...s, from: e.target.value }))} className="dw-border dw-focus" style={{ padding: "6px 8px", borderRadius: 6, fontSize: 12.5 }} /><input type="date" value={state.to} onChange={(e) => setState((s) => ({ ...s, to: e.target.value }))} className="dw-border dw-focus" style={{ padding: "6px 8px", borderRadius: 6, fontSize: 12.5 }} /></div>}
      {(column.type === "categorical" || column.type === "boolean") && (
        <div className="dw-scrollbar" style={{ maxHeight: 160, overflowY: "auto", display: "flex", flexDirection: "column", gap: 6 }}>
          {options.map((opt) => (
            <label key={opt} style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 12.5 }}>
              <input type="checkbox" checked={state.values.includes(opt)} onChange={(e) => setState((s) => ({ ...s, values: e.target.checked ? [...s.values, opt] : s.values.filter((v) => v !== opt) }))} />
              {opt}
            </label>
          ))}
        </div>
      )}
      {(column.type === "text" || column.type === "identifier") && <input placeholder="Contains…" value={state.query} onChange={(e) => setState((s) => ({ ...s, query: e.target.value }))} className="dw-border dw-focus" style={{ width: "100%", padding: "6px 8px", borderRadius: 6, fontSize: 12.5 }} />}
      <div className="flex items-center justify-end gap-2" style={{ marginTop: 12 }}><button onClick={onClose} className="btn-ghost dw-focus" style={{ padding: "5px 10px", fontSize: 12 }}>Cancel</button><button onClick={submit} className="btn-accent dw-focus" style={{ padding: "5px 12px", fontSize: 12 }}>Apply</button></div>
    </div>
  );
}

function FilterBar({ columns, filters, setFilters, rows }) {
  const [openCol, setOpenCol] = useState(null);
  const [pickerOpen, setPickerOpen] = useState(false);
  return (
    <div className="flex items-center gap-2 flex-wrap dw-noprint" style={{ marginBottom: 14, position: "relative" }}>
      <FilterIcon size={14} className="dw-ink3" />
      {filters.map((f, i) => (
        <span key={i} className="btn-chip" style={{ padding: "5px 10px", fontSize: 12, display: "inline-flex", alignItems: "center", gap: 6 }}>
          {titleCase(f.column)}
          <button onClick={() => setFilters((fs) => fs.filter((_, idx) => idx !== i))} style={{ background: "none", border: "none", cursor: "pointer", display: "flex" }} aria-label={`Remove ${f.column} filter`}><X size={11} /></button>
        </span>
      ))}
      <div style={{ position: "relative" }}>
        <button onClick={() => setPickerOpen((o) => !o)} className="btn-ghost dw-focus" style={{ padding: "5px 10px", fontSize: 12, display: "inline-flex", alignItems: "center", gap: 4 }}><Plus size={12} /> Add filter</button>
        {pickerOpen && (
          <div className="dw-card" style={{ position: "absolute", top: "calc(100% + 6px)", left: 0, zIndex: 20, padding: 6, minWidth: 180 }}>
            {columns.map((c) => (
              <button key={c.name} onClick={() => { setOpenCol(c.name); setPickerOpen(false); }} className="dw-focus" style={{ display: "block", width: "100%", textAlign: "left", padding: "7px 8px", fontSize: 12.5, background: "none", border: "none", cursor: "pointer", borderRadius: 6 }} onMouseEnter={(e) => (e.currentTarget.style.background = "var(--line-2)")} onMouseLeave={(e) => (e.currentTarget.style.background = "none")}>
                {titleCase(c.name)} <span className="dw-ink3 dw-mono">· {c.type}</span>
              </button>
            ))}
          </div>
        )}
        {openCol && <FilterPopover column={columns.find((c) => c.name === openCol)} rows={rows} onAdd={(f) => setFilters((fs) => [...fs.filter((x) => x.column !== f.column), f])} onClose={() => setOpenCol(null)} />}
      </div>
      {filters.length > 0 && <><span className="dw-ink3" style={{ fontSize: 12 }}>{filters.length} filter{filters.length === 1 ? "" : "s"} active</span><button onClick={() => setFilters([])} className="dw-focus" style={{ background: "none", border: "none", cursor: "pointer", color: "var(--accent)", fontSize: 12, fontWeight: 600 }}>Clear filters</button></>}
    </div>
  );
}

/* ----------------------------------------------------------------------- */
/*  DATA EXPLORER                                                           */
/* ----------------------------------------------------------------------- */

function DataExplorer({ rows, columns, allRows, filters, setFilters }) {
  const [query, setQuery] = useState("");
  const [sortCol, setSortCol] = useState(null);
  const [sortDir, setSortDir] = useState("asc");
  const [page, setPage] = useState(0);
  const pageSize = 8;
  const filtered = useMemo(() => {
    let r = rows;
    if (query.trim()) { const q = query.trim().toLowerCase(); r = r.filter((row) => Object.values(row).some((v) => String(v ?? "").toLowerCase().includes(q))); }
    if (sortCol) r = [...r].sort((a, b) => { const av = toNumber(a[sortCol]) ?? a[sortCol]; const bv = toNumber(b[sortCol]) ?? b[sortCol]; if (av === bv) return 0; return (av > bv ? 1 : -1) * (sortDir === "asc" ? 1 : -1); });
    return r;
  }, [rows, query, sortCol, sortDir]);
  const pageCount = Math.max(1, Math.ceil(filtered.length / pageSize));
  const pageRows = filtered.slice(page * pageSize, page * pageSize + pageSize);
  const toggleSort = (name) => { if (sortCol === name) setSortDir((d) => (d === "asc" ? "desc" : "asc")); else { setSortCol(name); setSortDir("asc"); } setPage(0); };
  return (
    <div className="dw-card" style={{ padding: 18 }}>
      <div className="flex items-center justify-between gap-3 flex-wrap" style={{ marginBottom: 14 }}>
        <div style={{ fontWeight: 650, fontSize: 14 }}>Data explorer</div>
        <div className="flex items-center gap-2 dw-border dw-noprint" style={{ borderRadius: 8, padding: "6px 10px", background: "var(--bg)" }}>
          <Search size={14} className="dw-ink3" />
          <input value={query} onChange={(e) => { setQuery(e.target.value); setPage(0); }} placeholder="Search rows" className="dw-focus" style={{ background: "transparent", border: "none", outline: "none", fontSize: 13, width: 160 }} />
        </div>
      </div>
      <FilterBar columns={columns} filters={filters} setFilters={setFilters} rows={allRows} />
      <div className="dw-scrollbar" style={{ overflowX: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
          <thead><tr>{columns.map((c) => (
            <th key={c.name} onClick={() => toggleSort(c.name)} className="dw-focus" tabIndex={0} style={{ textAlign: "left", padding: "8px 12px", borderBottom: "1px solid var(--line)", cursor: "pointer", whiteSpace: "nowrap", userSelect: "none" }}>
              <div className="flex items-center gap-1"><span style={{ fontWeight: 650 }}>{titleCase(c.name)}</span><span className="dw-mono dw-ink3" style={{ fontSize: 10 }}>{c.type}</span>{sortCol === c.name && (sortDir === "asc" ? <ChevronUp size={12} /> : <ChevronDown size={12} />)}</div>
            </th>
          ))}</tr></thead>
          <tbody>
            {pageRows.map((row, i) => <tr key={i} style={{ borderBottom: "1px solid var(--line-2)" }}>{columns.map((c) => <td key={c.name} style={{ padding: "8px 12px", color: isEmptyCell(row[c.name]) ? "var(--ink-3)" : "var(--ink)", whiteSpace: "nowrap" }}>{isEmptyCell(row[c.name]) ? "—" : String(row[c.name])}</td>)}</tr>)}
            {pageRows.length === 0 && <tr><td colSpan={columns.length} style={{ padding: "24px 12px", textAlign: "center", color: "var(--ink-3)", fontSize: 13 }}>No rows match the current filters.</td></tr>}
          </tbody>
        </table>
      </div>
      <div className="flex items-center justify-between dw-noprint" style={{ marginTop: 12 }}>
        <span className="dw-ink3" style={{ fontSize: 12 }}>{filtered.length.toLocaleString()} rows{query ? ` matching "${query}"` : ""}</span>
        <div className="flex items-center gap-2"><button disabled={page === 0} onClick={() => setPage((p) => Math.max(0, p - 1))} className="btn-ghost dw-focus" style={{ padding: "5px 10px", fontSize: 12, opacity: page === 0 ? 0.4 : 1 }}>Prev</button><span className="dw-mono dw-ink3" style={{ fontSize: 12 }}>{page + 1} / {pageCount}</span><button disabled={page >= pageCount - 1} onClick={() => setPage((p) => Math.min(pageCount - 1, p + 1))} className="btn-ghost dw-focus" style={{ padding: "5px 10px", fontSize: 12, opacity: page >= pageCount - 1 ? 0.4 : 1 }}>Next</button></div>
      </div>
    </div>
  );
}

/* ----------------------------------------------------------------------- */
/*  DATA QUALITY                                                            */
/* ----------------------------------------------------------------------- */

function DataQuality({ quality, rowCount }) {
  const items = [
    { label: "Complete", value: `${quality.completePct}%`, tone: quality.completePct > 95 ? "positive" : "warn" },
    { label: "Missing values", value: quality.missing.toLocaleString(), tone: quality.missing === 0 ? "positive" : "neutral" },
    { label: "Duplicate rows", value: quality.duplicates.toLocaleString(), tone: quality.duplicates === 0 ? "positive" : "warn" },
    { label: "Columns to review", value: quality.flaggedCount, tone: quality.flaggedCount === 0 ? "positive" : "warn" },
  ];
  return (
    <div className="dw-card" style={{ padding: 18 }}>
      <div style={{ fontWeight: 650, fontSize: 14, marginBottom: 4 }}>Data quality</div>
      <p className="dw-ink3" style={{ fontSize: 12.5, marginBottom: 14 }}>A quick read on how clean {rowCount.toLocaleString()} rows came in — nothing to fix, just useful to know.</p>
      <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
        {items.map((it, i) => <div key={i} style={{ background: "var(--bg)", border: "1px solid var(--line-2)", borderRadius: 8, padding: "12px 12px" }}><div className="dw-mono dw-display" style={{ fontSize: 19, color: it.tone === "positive" ? "var(--positive)" : it.tone === "warn" ? "var(--warn)" : "var(--ink)" }}>{it.value}</div><div className="dw-ink3" style={{ fontSize: 11.5, marginTop: 2 }}>{it.label}</div></div>)}
      </div>
      {quality.flaggedColumns.length > 0 && <p className="dw-ink3" style={{ fontSize: 12, marginTop: 12 }}>Worth a look: <span className="dw-ink2">{quality.flaggedColumns.map(titleCase).join(", ")}</span></p>}
    </div>
  );
}

/* ----------------------------------------------------------------------- */
/*  EXPLORE YOUR DATA (Q&A)                                                 */
/* ----------------------------------------------------------------------- */

function ExploreData({ rows, analysis }) {
  const suggested = useMemo(() => buildSuggestedQuestions(analysis), [analysis]);
  const [input, setInput] = useState("");
  const [result, setResult] = useState(null);
  const [activeQ, setActiveQ] = useState(null);
  const ask = (q) => { if (!q.trim()) return; setActiveQ(q); setResult(answerQuestion(q, rows, analysis)); };
  return (
    <div className="dw-card dw-noprint" style={{ padding: 18 }} id="explore-data-qa">
      <div className="flex items-center gap-2" style={{ marginBottom: 4 }}><MessageCircleQuestion size={16} className="dw-accent" /><div style={{ fontWeight: 650, fontSize: 14 }}>Explore your data</div></div>
      <p className="dw-ink3" style={{ fontSize: 12.5, marginBottom: 14 }}>Ask a question about this dataset, or try one of the suggestions below.</p>
      <div className="flex flex-wrap gap-2" style={{ marginBottom: 14 }}>{suggested.map((q, i) => <button key={i} onClick={() => ask(q)} className="btn-chip dw-focus" style={{ padding: "6px 12px", fontSize: 12.5, cursor: "pointer" }}>{q}</button>)}</div>
      <div className="flex items-center gap-2 dw-border" style={{ borderRadius: 8, padding: "8px 10px", background: "var(--bg)" }}>
        <input value={input} onChange={(e) => setInput(e.target.value)} onKeyDown={(e) => { if (e.key === "Enter") ask(input); }} placeholder="e.g. Which region has the highest average profit?" className="dw-focus" style={{ flex: 1, background: "transparent", border: "none", outline: "none", fontSize: 13 }} />
        <button onClick={() => ask(input)} className="btn-primary dw-focus" style={{ padding: "7px 14px", fontSize: 12.5 }}>Ask</button>
      </div>
      {result && (
        <div className="dw-rise" style={{ marginTop: 16, padding: 14, background: "var(--bg)", border: "1px solid var(--line-2)", borderRadius: 8 }}>
          <div className="dw-ink3" style={{ fontSize: 11.5, marginBottom: 4 }}>"{activeQ}"</div>
          <div style={{ fontWeight: 650, fontSize: 14.5 }}>{result.answer}</div>
          {result.detail && <p className="dw-ink2" style={{ fontSize: 13, marginTop: 6, lineHeight: 1.55 }}>{result.detail}</p>}
          {result.chartData && result.chartData.length > 0 && (
            <div style={{ width: "100%", height: 160, marginTop: 12 }}>
              <ResponsiveContainer>
                <BarChart data={result.chartData} margin={{ top: 4, right: 8, left: -18, bottom: 0 }}>
                  <CartesianGrid stroke="var(--line-2)" vertical={false} />
                  <XAxis dataKey={result.chartData[0].name !== undefined ? "name" : "month"} tick={{ fontSize: 10, fill: "var(--ink-3)" }} axisLine={{ stroke: "var(--line)" }} tickLine={false} interval={0} angle={-14} textAnchor="end" height={40} />
                  <YAxis tick={{ fontSize: 10, fill: "var(--ink-3)" }} axisLine={false} tickLine={false} width={36} />
                  <Tooltip contentStyle={{ borderRadius: 8, border: "1px solid var(--line)", fontSize: 12 }} />
                  <Bar dataKey="value" fill="#2C4BFF" radius={[4, 4, 0, 0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          )}
        </div>
      )}
    </div>
  );
}

/* ----------------------------------------------------------------------- */
/*  CUSTOM CHART BUILDER MODAL                                              */
/* ----------------------------------------------------------------------- */

function ChartBuilderModal({ columns, rows, filters, initial, onClose, onSave }) {
  const [cfg, setCfg] = useState(() => {
    if (initial) return { ...initial };
    const catCol = columns.find((c) => c.type === "categorical" || c.type === "boolean");
    const numCol = columns.find((c) => c.type === "numeric");
    const xCol = catCol?.name || columns[0]?.name || "";
    return { chartType: "bar", xCol, yCol: numCol?.name || "", groupCol: "", agg: "sum", title: "", sort: "desc", limit: "10", showValues: false, showLegend: true, showGrid: true, titleTouched: false };
  });
  const xColMeta = columns.find((c) => c.name === cfg.xCol);
  const yColMeta = columns.find((c) => c.name === cfg.yCol);
  const validAggs = validAggsFor(yColMeta?.type);

  const update = (patch) => setCfg((c) => {
    const next = { ...c, ...patch };
    if (patch.xCol !== undefined || patch.yCol !== undefined) {
      const nx = columns.find((cc) => cc.name === next.xCol);
      const ny = columns.find((cc) => cc.name === next.yCol);
      if (!patch.chartType) next.chartType = suggestChartType(nx?.type, ny?.type);
      if (!validAggsFor(ny?.type).includes(next.agg)) next.agg = validAggsFor(ny?.type)[0];
    }
    if (!next.titleTouched) next.title = autoTitle(next, columns);
    return next;
  });

  const error = validateChartConfig(cfg, columns);
  const preview = !error ? computeCustomChart(cfg, rows, columns) : null;

  const eligibleX = columns.filter((c) => c.type !== "identifier");
  const eligibleY = columns.filter((c) => c.type === "numeric");

  return (
    <div className="dw-overlay dw-noprint" onClick={onClose}>
      <div onClick={(e) => e.stopPropagation()} className="dw-card dw-rise" style={{ width: "100%", maxWidth: 880, maxHeight: "88vh", overflowY: "auto", padding: 0 }}>
        <div className="flex items-center justify-between" style={{ padding: "18px 22px", borderBottom: "1px solid var(--line)" }}>
          <div className="dw-display" style={{ fontSize: 17 }}>Build a chart</div>
          <button onClick={onClose} className="dw-focus" style={{ background: "none", border: "none", cursor: "pointer" }}><X size={18} className="dw-ink3" /></button>
        </div>
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-0">
          <div style={{ padding: 22, borderRight: "1px solid var(--line)" }}>
            <div className="dw-eyebrow" style={{ marginBottom: 8 }}>Choose chart type</div>
            <div className="flex flex-wrap gap-2" style={{ marginBottom: 18 }}>
              {CHART_TYPE_OPTIONS.map((t) => <button key={t.id} aria-pressed={cfg.chartType === t.id} onClick={() => update({ chartType: t.id })} className="btn-chip dw-focus" style={{ padding: "6px 12px", fontSize: 12.5 }}>{t.label}</button>)}
            </div>

            <div className="dw-eyebrow" style={{ marginBottom: 6 }}>{["scatter"].includes(cfg.chartType) ? "First column" : "X-axis"}</div>
            <select value={cfg.xCol} onChange={(e) => update({ xCol: e.target.value })} className="dw-border dw-focus" style={{ width: "100%", padding: "8px 10px", borderRadius: 8, fontSize: 13, marginBottom: 16 }}>
              <option value="">Select a column</option>
              {eligibleX.map((c) => <option key={c.name} value={c.name}>{titleCase(c.name)} ({c.type})</option>)}
            </select>

            {cfg.chartType !== "histogram" && (
              <>
                <div className="dw-eyebrow" style={{ marginBottom: 6 }}>{cfg.chartType === "scatter" ? "Second column" : "Y-axis"}</div>
                <select value={cfg.yCol} onChange={(e) => update({ yCol: e.target.value })} className="dw-border dw-focus" style={{ width: "100%", padding: "8px 10px", borderRadius: 8, fontSize: 13, marginBottom: 16 }}>
                  <option value="">{cfg.chartType === "donut" ? "Count of rows (default)" : "Select a metric"}</option>
                  {eligibleY.map((c) => <option key={c.name} value={c.name}>{titleCase(c.name)}</option>)}
                </select>
              </>
            )}

            {!["scatter", "histogram", "table"].includes(cfg.chartType) && cfg.yCol && (
              <>
                <div className="dw-eyebrow" style={{ marginBottom: 6 }}>Aggregation</div>
                <div className="flex flex-wrap gap-2" style={{ marginBottom: 16 }}>
                  {validAggs.map((a) => <button key={a} aria-pressed={cfg.agg === a} onClick={() => update({ agg: a })} className="btn-chip dw-focus" style={{ padding: "5px 11px", fontSize: 12 }}>{AGG_LABELS[a]}</button>)}
                </div>
              </>
            )}

            <div className="dw-eyebrow" style={{ marginBottom: 6 }}>Chart title</div>
            <input value={cfg.title} onChange={(e) => update({ title: e.target.value, titleTouched: true })} className="dw-border dw-focus" style={{ width: "100%", padding: "8px 10px", borderRadius: 8, fontSize: 13, marginBottom: 16 }} />

            <div className="grid grid-cols-2 gap-3" style={{ marginBottom: 8 }}>
              {["bar", "hbar", "donut"].includes(cfg.chartType) && (
                <div>
                  <div className="dw-eyebrow" style={{ marginBottom: 6 }}>Sort</div>
                  <div className="dw-seg"><button aria-pressed={cfg.sort === "desc"} onClick={() => update({ sort: "desc" })}>Desc</button><button aria-pressed={cfg.sort === "asc"} onClick={() => update({ sort: "asc" })}>Asc</button></div>
                </div>
              )}
              {["bar", "hbar", "donut"].includes(cfg.chartType) && (
                <div>
                  <div className="dw-eyebrow" style={{ marginBottom: 6 }}>Limit</div>
                  <select value={cfg.limit} onChange={(e) => update({ limit: e.target.value })} className="dw-border dw-focus" style={{ width: "100%", padding: "6px 8px", borderRadius: 8, fontSize: 12.5 }}>
                    <option value="5">Top 5</option><option value="10">Top 10</option><option value="20">Top 20</option><option value="all">All</option>
                  </select>
                </div>
              )}
            </div>
            <div className="flex items-center gap-4" style={{ marginTop: 10 }}>
              <label className="flex items-center gap-2" style={{ fontSize: 12.5 }}><input type="checkbox" checked={cfg.showLegend} onChange={(e) => update({ showLegend: e.target.checked })} /> Legend</label>
              <label className="flex items-center gap-2" style={{ fontSize: 12.5 }}><input type="checkbox" checked={cfg.showGrid} onChange={(e) => update({ showGrid: e.target.checked })} /> Grid lines</label>
            </div>
            {filters.length > 0 && <div className="dw-accent" style={{ fontSize: 11.5, marginTop: 14, fontWeight: 600 }}>Using current filters ({filters.length})</div>}
          </div>

          <div style={{ padding: 22 }}>
            <div className="dw-eyebrow" style={{ marginBottom: 8 }}>Live preview</div>
            {error ? (
              <div style={{ padding: 16, background: "var(--warn-soft)", color: "var(--warn)", borderRadius: 8, fontSize: 13 }}>{error}</div>
            ) : (
              <ChartCard chart={{ ...preview, title: cfg.title || preview.title }} />
            )}
          </div>
        </div>
        <div className="flex items-center justify-end gap-2" style={{ padding: "16px 22px", borderTop: "1px solid var(--line)" }}>
          <button onClick={onClose} className="btn-ghost dw-focus" style={{ padding: "9px 16px", fontSize: 13.5 }}>Cancel</button>
          <button disabled={!!error} onClick={() => !error && onSave({ ...cfg, id: initial?.id || `chart-${Date.now()}` })} className="btn-accent dw-focus" style={{ padding: "9px 18px", fontSize: 13.5 }}>{initial ? "Save changes" : "Add to Dashboard"}</button>
        </div>
      </div>
    </div>
  );
}

/* ----------------------------------------------------------------------- */
/*  BUSINESS REPORT — CONFIG MODAL                                          */
/* ----------------------------------------------------------------------- */

function ColumnCheckRow({ col, checked, recommended, onToggle }) {
  return (
    <label style={{ display: "flex", alignItems: "center", gap: 8, padding: "6px 0", cursor: "pointer", fontSize: 13 }}>
      <span className="dw-check" data-checked={checked} onClick={(e) => { e.preventDefault(); onToggle(); }}>{checked && <Check size={10} color="#fff" />}</span>
      <span>{titleCase(col.name)}</span>
      <span className="dw-mono dw-ink3" style={{ fontSize: 10 }}>{col.type}</span>
      {recommended && <span style={{ fontSize: 10, fontWeight: 700, color: "var(--accent)", background: "var(--accent-soft)", padding: "1px 6px", borderRadius: 5 }}>Recommended</span>}
    </label>
  );
}

function ReportConfigModal({ analysis, filters, customCharts, fileMeta, onClose, onGenerate }) {
  const reportTypes = useMemo(() => detectReportTypes(analysis.columns), [analysis.columns]);
  const dims = analysis.columns.filter((c) => c.type === "categorical" || c.type === "boolean");
  const metrics = analysis.columns.filter((c) => c.type === "numeric");
  const dates = analysis.columns.filter((c) => c.type === "date");
  const identifiers = analysis.columns.filter((c) => c.type === "identifier");
  const recommended = { metrics: [analysis.moneyCol?.name, analysis.qtyCol?.name].filter(Boolean), dimensions: [analysis.catCol?.name].filter(Boolean), dates: [analysis.dateCol?.name].filter(Boolean) };

  const [reportType, setReportType] = useState(reportTypes[0]);
  const [selected, setSelected] = useState({ metrics: recommended.metrics, dimensions: recommended.dimensions, dates: recommended.dates });
  const [focus, setFocus] = useState([]);
  const [context, setContext] = useState("");
  const [includeCustomCharts, setIncludeCustomCharts] = useState(false);
  const [includedChartIds, setIncludedChartIds] = useState(customCharts.map((c) => c.id));
  const [warn, setWarn] = useState("");

  const toggle = (group, name) => setSelected((s) => ({ ...s, [group]: s[group].includes(name) ? s[group].filter((n) => n !== name) : [...s[group], name] }));
  const selectAll = (group, list) => setSelected((s) => ({ ...s, [group]: list.map((c) => c.name) }));
  const clearAll = (group) => setSelected((s) => ({ ...s, [group]: [] }));
  const toggleFocus = (f) => setFocus((arr) => (arr.includes(f) ? arr.filter((x) => x !== f) : [...arr, f]));

  const generate = () => {
    if (selected.metrics.length === 0) { setWarn("Choose at least one metric to continue."); return; }
    onGenerate({ type: reportType, selected, focus, context, includeCustomCharts, includedChartIds });
  };

  return (
    <div className="dw-overlay dw-noprint" onClick={onClose}>
      <div onClick={(e) => e.stopPropagation()} className="dw-card dw-rise" style={{ width: "100%", maxWidth: 720, maxHeight: "88vh", overflowY: "auto", padding: 0 }}>
        <div className="flex items-center justify-between" style={{ padding: "18px 22px", borderBottom: "1px solid var(--line)" }}>
          <div>
            <div className="dw-display" style={{ fontSize: 17 }}>Generate Business Report</div>
            <div className="dw-ink3" style={{ fontSize: 12, marginTop: 2 }}>Based on {fileMeta?.name}{filters.length > 0 ? ` · using current filters (${filters.length})` : ""}</div>
          </div>
          <button onClick={onClose} className="dw-focus" style={{ background: "none", border: "none", cursor: "pointer" }}><X size={18} className="dw-ink3" /></button>
        </div>

        <div style={{ padding: 22 }}>
          <div className="dw-eyebrow" style={{ marginBottom: 8 }}>Report type</div>
          <div className="flex flex-wrap gap-2" style={{ marginBottom: 22 }}>{reportTypes.map((t) => <button key={t} aria-pressed={reportType === t} onClick={() => setReportType(t)} className="btn-chip dw-focus" style={{ padding: "7px 13px", fontSize: 12.5 }}>{t}</button>)}</div>

          <div className="dw-eyebrow" style={{ marginBottom: 10 }}>Choose what to analyze</div>
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-4" style={{ marginBottom: 20 }}>
            <div>
              <div className="flex items-center justify-between" style={{ marginBottom: 4 }}><span style={{ fontWeight: 650, fontSize: 12.5 }}>Metrics</span><span className="dw-ink3" style={{ fontSize: 11 }}><button onClick={() => selectAll("metrics", metrics)} style={{ background: "none", border: "none", cursor: "pointer", color: "var(--accent)" }}>All</button> · <button onClick={() => clearAll("metrics")} style={{ background: "none", border: "none", cursor: "pointer", color: "var(--accent)" }}>None</button></span></div>
              {metrics.map((c) => <ColumnCheckRow key={c.name} col={c} checked={selected.metrics.includes(c.name)} recommended={recommended.metrics.includes(c.name)} onToggle={() => toggle("metrics", c.name)} />)}
              {metrics.length === 0 && <div className="dw-ink3" style={{ fontSize: 12 }}>No numeric columns found.</div>}
            </div>
            <div>
              <div className="flex items-center justify-between" style={{ marginBottom: 4 }}><span style={{ fontWeight: 650, fontSize: 12.5 }}>Dimensions</span><span className="dw-ink3" style={{ fontSize: 11 }}><button onClick={() => selectAll("dimensions", dims)} style={{ background: "none", border: "none", cursor: "pointer", color: "var(--accent)" }}>All</button> · <button onClick={() => clearAll("dimensions")} style={{ background: "none", border: "none", cursor: "pointer", color: "var(--accent)" }}>None</button></span></div>
              {dims.map((c) => <ColumnCheckRow key={c.name} col={c} checked={selected.dimensions.includes(c.name)} recommended={recommended.dimensions.includes(c.name)} onToggle={() => toggle("dimensions", c.name)} />)}
              {identifiers.map((c) => <ColumnCheckRow key={c.name} col={c} checked={selected.dimensions.includes(c.name)} recommended={false} onToggle={() => toggle("dimensions", c.name)} />)}
              {dims.length === 0 && identifiers.length === 0 && <div className="dw-ink3" style={{ fontSize: 12 }}>No category columns found.</div>}
            </div>
            <div>
              <div style={{ fontWeight: 650, fontSize: 12.5, marginBottom: 4 }}>Date fields</div>
              {dates.map((c) => <ColumnCheckRow key={c.name} col={c} checked={selected.dates.includes(c.name)} recommended={recommended.dates.includes(c.name)} onToggle={() => toggle("dates", c.name)} />)}
              {dates.length === 0 && <div className="dw-ink3" style={{ fontSize: 12 }}>No date columns found.</div>}
            </div>
          </div>

          <div className="dw-eyebrow" style={{ marginBottom: 8 }}>What should this report focus on?</div>
          <div className="flex flex-wrap gap-2" style={{ marginBottom: 16 }}>{FOCUS_OPTIONS.map((f) => <button key={f} aria-pressed={focus.includes(f)} onClick={() => toggleFocus(f)} className="btn-chip dw-focus" style={{ padding: "6px 12px", fontSize: 12 }}>{f}</button>)}</div>

          <div className="dw-eyebrow" style={{ marginBottom: 6 }}>Additional context (optional)</div>
          <textarea value={context} onChange={(e) => setContext(e.target.value)} placeholder="Example: Focus on areas that need management attention." className="dw-border dw-focus" style={{ width: "100%", padding: "10px 12px", borderRadius: 8, fontSize: 13, minHeight: 60, marginBottom: 18, fontFamily: "inherit" }} />

          {customCharts.length > 0 && (
            <>
              <div className="flex items-center justify-between" style={{ marginBottom: 8 }}>
                <span className="dw-eyebrow">Include custom charts</span>
                <label style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 12.5, cursor: "pointer" }}><input type="checkbox" checked={includeCustomCharts} onChange={(e) => setIncludeCustomCharts(e.target.checked)} /> On</label>
              </div>
              {includeCustomCharts && (
                <div style={{ marginBottom: 18 }}>
                  {customCharts.map((c) => (
                    <label key={c.id} style={{ display: "flex", alignItems: "center", gap: 8, padding: "5px 0", fontSize: 13, cursor: "pointer" }}>
                      <span className="dw-check" data-checked={includedChartIds.includes(c.id)} onClick={() => setIncludedChartIds((ids) => ids.includes(c.id) ? ids.filter((x) => x !== c.id) : [...ids, c.id])}>{includedChartIds.includes(c.id) && <Check size={10} color="#fff" />}</span>
                      {c.title}
                    </label>
                  ))}
                </div>
              )}
            </>
          )}

          {warn && <div style={{ color: "var(--negative)", fontSize: 12.5, marginBottom: 12 }}>{warn}</div>}
        </div>

        <div className="flex items-center justify-end gap-2" style={{ padding: "16px 22px", borderTop: "1px solid var(--line)" }}>
          <button onClick={onClose} className="btn-ghost dw-focus" style={{ padding: "9px 16px", fontSize: 13.5 }}>Cancel</button>
          <button onClick={generate} className="btn-accent dw-focus" style={{ padding: "9px 18px", fontSize: 13.5 }}>Generate Business Report</button>
        </div>
      </div>
    </div>
  );
}

/* ----------------------------------------------------------------------- */
/*  REPORT PROCESSING + PREVIEW                                             */
/* ----------------------------------------------------------------------- */

function ReportProcessingOverlay({ stageIndex }) {
  return (
    <div className="dw-overlay dw-noprint">
      <div className="dw-card dw-fade-in" style={{ padding: 32, width: 340 }}>
        <div className="dw-display" style={{ fontSize: 16, marginBottom: 18 }}>Preparing your report</div>
        <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
          {REPORT_STAGES.map((s, i) => (
            <div key={i} className="flex items-center gap-3">
              <div style={{ width: 18, height: 18, borderRadius: "50%", display: "flex", alignItems: "center", justifyContent: "center", background: i < stageIndex ? "var(--positive)" : i === stageIndex ? "var(--accent)" : "var(--line-2)", flexShrink: 0 }}>{i < stageIndex ? <Check size={11} color="#fff" /> : i === stageIndex ? <span className="dw-skeleton" style={{ width: 6, height: 6, borderRadius: "50%" }} /> : null}</div>
              <span style={{ fontSize: 13.5, color: i <= stageIndex ? "var(--ink)" : "var(--ink-3)" }}>{s}</span>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

function ReportSection({ label, children }) {
  return <section style={{ marginBottom: 26 }}><div className="dw-eyebrow" style={{ marginBottom: 10 }}>{label}</div>{children}</section>;
}

function ReportPreviewPage({ report, onBack, onDownloadPDF, onDownloadCSV }) {
  return (
    <div className="dw">
      <Tokens />
      <header className="dw-border dw-noprint" style={{ borderTop: "none", borderLeft: "none", borderRight: "none" }}>
        <div style={{ maxWidth: 860, margin: "0 auto", padding: "16px 24px", display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 10 }}>
          <button onClick={onBack} className="btn-ghost dw-focus" style={{ padding: "8px 14px", fontSize: 13 }}>← Back to Dashboard</button>
          <div className="flex items-center gap-2">
            <button onClick={onDownloadCSV} className="btn-ghost dw-focus" style={{ padding: "8px 14px", fontSize: 13, display: "flex", alignItems: "center", gap: 6 }}><Download size={14} /> Download CSV Summary</button>
            <button onClick={onDownloadPDF} className="btn-accent dw-focus" style={{ padding: "8px 16px", fontSize: 13, display: "flex", alignItems: "center", gap: 6 }}><Printer size={14} /> Download PDF</button>
          </div>
        </div>
      </header>

      <main style={{ maxWidth: 780, margin: "0 auto", padding: "36px 24px 90px" }}>
        <div className="dw-card dw-fade-in" style={{ padding: "36px 36px 30px", marginBottom: 26 }}>
          <div className="dw-eyebrow" style={{ marginBottom: 10 }}>Report Preview</div>
          <h1 className="dw-display" style={{ fontSize: 30, marginBottom: 6 }}>{report.title}</h1>
          <p className="dw-ink2" style={{ fontSize: 14.5, marginBottom: 16 }}>{report.subtitle}</p>
          <div className="dw-mono dw-ink3" style={{ fontSize: 11.5, display: "flex", flexWrap: "wrap", gap: "4px 16px" }}>
            <span>Generated {report.meta.dateGenerated}</span><span>{report.meta.rows.toLocaleString()} rows analyzed</span><span>{report.meta.columns} columns used</span>
            {report.meta.filtersActive > 0 && <span>{report.meta.filtersActive} filter{report.meta.filtersActive === 1 ? "" : "s"} applied</span>}
          </div>
          {(report.meta.metrics.length > 0 || report.meta.dimensions.length > 0) && (
            <div className="dw-ink3" style={{ fontSize: 12, marginTop: 10 }}>
              {report.meta.metrics.length > 0 && <>Metrics: <span className="dw-ink2">{report.meta.metrics.map(titleCase).join(", ")}</span>. </>}
              {report.meta.dimensions.length > 0 && <>Dimensions: <span className="dw-ink2">{report.meta.dimensions.map(titleCase).join(", ")}</span>.</>}
            </div>
          )}
        </div>

        <ReportSection label="Executive Summary"><div className="dw-card" style={{ padding: 20 }}><p style={{ fontSize: 14.5, lineHeight: 1.7 }}>{report.executiveSummary}</p></div></ReportSection>

        <ReportSection label="Key Performance Indicators">
          <div className="grid grid-cols-2 sm:grid-cols-3 gap-3">{report.kpis.map((k, i) => <div key={i} className="dw-card" style={{ padding: "14px 16px" }}><div className="dw-eyebrow">{k.label}</div><div className="dw-mono dw-display" style={{ fontSize: 21, marginTop: 6 }}>{k.value}</div></div>)}</div>
        </ReportSection>

        {report.trend && (
          <ReportSection label="Performance Trends">
            <div className="dw-card" style={{ padding: 20, marginBottom: 12 }}>
              <p style={{ fontSize: 13.5, lineHeight: 1.65 }}>
                The metric {report.trend.up ? "increased" : "decreased"} from <b>{report.trend.first.month}</b> to <b>{report.trend.last.month}</b>{report.trend.changePct !== null ? ` (${report.trend.changePct >= 0 ? "+" : ""}${report.trend.changePct}%)` : ""}.
                The strongest period was <b>{report.trend.strongest.month}</b>, and the weakest was <b>{report.trend.weakest.month}</b>.
              </p>
            </div>
            <ChartCard chart={{ type: "area", title: "Trend over time", data: report.trend.series, timeAware: false }} />
          </ReportSection>
        )}

        {report.segments.length > 0 && report.segments.map((seg, i) => (
          <ReportSection key={i} label={seg.title}>
            <div className="dw-card" style={{ padding: 20, marginBottom: 12 }}>
              {seg.top && <p style={{ fontSize: 13.5, lineHeight: 1.65 }}>Top performer: <b>{seg.top.name}</b>{seg.contributionPct !== null ? ` (${seg.contributionPct}% of total)` : ""}.{seg.bottom ? ` Lowest average: ${seg.bottom.name}.` : ""}</p>}
            </div>
            <ChartCard chart={{ type: "bar", title: seg.title, data: seg.data }} />
          </ReportSection>
        ))}

        {report.charts.map((c, i) => <ReportSection key={`auto-${i}`} label="Chart"><ChartCard chart={c} /></ReportSection>)}
        {report.customCharts.map((c, i) => <ReportSection key={`custom-${i}`} label="Custom Chart"><ChartCard chart={{ ...c, title: c.title }} /></ReportSection>)}

        <ReportSection label="Key Findings">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">{report.keyFindings.map((f, i) => <div key={i} className="dw-card" style={{ padding: 16 }}><div style={{ fontWeight: 650, fontSize: 13.5, marginBottom: 6 }}>{f.title}</div><p className="dw-ink2" style={{ fontSize: 12.5, lineHeight: 1.55 }}>{f.body}</p></div>)}</div>
        </ReportSection>

        {report.areasToWatch.length > 0 && (
          <ReportSection label="Areas to Watch">
            <div className="dw-card" style={{ padding: 20 }}><ul style={{ margin: 0, paddingLeft: 18 }}>{report.areasToWatch.map((a, i) => <li key={i} style={{ fontSize: 13.5, lineHeight: 1.7, color: "var(--ink-2)" }}>{a}</li>)}</ul></div>
          </ReportSection>
        )}

        <ReportSection label="Data Quality">
          <div className="dw-card" style={{ padding: 20 }}>
            <p style={{ fontSize: 13.5, lineHeight: 1.65 }}><b>{report.quality.completePct}% complete.</b> {report.quality.missing} missing value{report.quality.missing === 1 ? "" : "s"} and {report.quality.duplicates} duplicate row{report.quality.duplicates === 1 ? "" : "s"} were found.{report.quality.flaggedColumns.length > 0 ? ` ${report.quality.flaggedColumns.map(titleCase).join(", ")} contain a notable share of missing data.` : ""}</p>
          </div>
        </ReportSection>

        {report.recommendations.length > 0 && (
          <ReportSection label="Suggested Actions">
            <div className="dw-card" style={{ padding: 20 }}><ol style={{ margin: 0, paddingLeft: 18 }}>{report.recommendations.map((r, i) => <li key={i} style={{ fontSize: 13.5, lineHeight: 1.75, color: "var(--ink-2)" }}>{r}</li>)}</ol></div>
          </ReportSection>
        )}

        <div className="dw-ink3" style={{ textAlign: "center", fontSize: 11.5, marginTop: 40, paddingTop: 20, borderTop: "1px solid var(--line)" }}>Generated by DataWise · {report.meta.dateGenerated}</div>
      </main>
    </div>
  );
}

/* ----------------------------------------------------------------------- */
/*  UPLOAD                                                                  */
/* ----------------------------------------------------------------------- */

function UploadArea({ onFile, onSample, error }) {
  const [dragging, setDragging] = useState(false);
  const inputRef = useRef(null);
  return (
    <div onDragOver={(e) => { e.preventDefault(); setDragging(true); }} onDragLeave={() => setDragging(false)} onDrop={(e) => { e.preventDefault(); setDragging(false); const f = e.dataTransfer.files?.[0]; if (f) onFile(f); }} className="dw-card" style={{ padding: 44, textAlign: "center", borderStyle: "dashed", borderWidth: 2, borderColor: dragging ? "var(--accent)" : "var(--line)", background: dragging ? "var(--accent-soft)" : "var(--surface)", transition: "border-color .15s ease, background .15s ease, transform .15s ease", transform: dragging ? "scale(1.01)" : "scale(1)" }}>
      <div style={{ width: 52, height: 52, borderRadius: 12, background: "var(--accent-soft)", display: "flex", alignItems: "center", justifyContent: "center", margin: "0 auto 16px" }}><Upload size={22} color="var(--accent)" /></div>
      <div className="dw-display" style={{ fontSize: 18 }}>Drop your spreadsheet here</div>
      <div className="dw-ink3" style={{ fontSize: 13, marginTop: 4 }}>CSV, XLS, XLSX</div>
      <div className="flex items-center justify-center gap-3" style={{ marginTop: 20, flexWrap: "wrap" }}>
        <button className="btn-accent dw-focus" style={{ padding: "10px 18px", fontSize: 13.5 }} onClick={() => inputRef.current?.click()}>Choose a file</button>
        <button className="btn-ghost dw-focus" style={{ padding: "10px 18px", fontSize: 13.5 }} onClick={() => onSample("ecommerce")}>Try with sample data</button>
      </div>
      <p className="dw-ink3" style={{ fontSize: 11.5, marginTop: 16 }}>Your data stays in your browser whenever possible.</p>
      <input ref={inputRef} type="file" accept=".csv,.xls,.xlsx" style={{ display: "none" }} onChange={(e) => { const f = e.target.files?.[0]; if (f) onFile(f); e.target.value = ""; }} />
      {error && <div className="dw-negative" style={{ marginTop: 16, fontSize: 13, display: "flex", alignItems: "center", justifyContent: "center", gap: 6 }}><AlertCircle size={14} /> {error}</div>}
    </div>
  );
}

/* ----------------------------------------------------------------------- */
/*  PROCESSING OVERLAY                                                      */
/* ----------------------------------------------------------------------- */

const STAGES = ["Reading file…", "Understanding columns…", "Analyzing your data…", "Building your dashboard…", "Almost there…"];
function ProcessingOverlay({ stageIndex }) {
  return (
    <div className="dw" style={{ minHeight: "60vh", display: "flex", alignItems: "center", justifyContent: "center", padding: 24 }}>
      <Tokens />
      <div className="dw-card dw-fade-in" style={{ padding: 32, width: 340 }}>
        <div className="dw-display" style={{ fontSize: 16, marginBottom: 18 }}>Preparing your dashboard</div>
        <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
          {STAGES.map((s, i) => (
            <div key={i} className="flex items-center gap-3">
              <div style={{ width: 18, height: 18, borderRadius: "50%", display: "flex", alignItems: "center", justifyContent: "center", background: i < stageIndex ? "var(--positive)" : i === stageIndex ? "var(--accent)" : "var(--line-2)", flexShrink: 0 }}>{i < stageIndex ? <Check size={11} color="#fff" /> : i === stageIndex ? <span className="dw-skeleton" style={{ width: 6, height: 6, borderRadius: "50%" }} /> : null}</div>
              <span style={{ fontSize: 13.5, color: i <= stageIndex ? "var(--ink)" : "var(--ink-3)" }}>{s}</span>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

/* ----------------------------------------------------------------------- */
/*  LANDING PAGE PIECES                                                     */
/* ----------------------------------------------------------------------- */

function MiniDashboardPreview() {
  const bars = [38, 62, 45, 80, 54, 70, 92];
  return (
    <div className="dw-card dw-fade-in" style={{ padding: 20, position: "relative", overflow: "hidden" }}>
      <div className="flex items-center justify-between" style={{ marginBottom: 14 }}>
        <div className="dw-mono dw-ink3" style={{ fontSize: 11 }}>Sales_2026.xlsx · 12,482 rows</div>
        <div style={{ display: "flex", gap: 4 }}><span style={{ width: 7, height: 7, borderRadius: 99, background: "var(--line)" }} /><span style={{ width: 7, height: 7, borderRadius: 99, background: "var(--line)" }} /><span style={{ width: 7, height: 7, borderRadius: 99, background: "var(--line)" }} /></div>
      </div>
      <div className="grid grid-cols-3 gap-2" style={{ marginBottom: 14 }}>
        {[["Revenue", "$482K", true], ["Orders", "6,204", false], ["Avg. Value", "$77.70", true]].map(([l, v, up], i) => (
          <div key={i} style={{ background: "var(--bg)", border: "1px solid var(--line-2)", borderRadius: 8, padding: "10px 12px" }}>
            <div className="dw-ink3" style={{ fontSize: 9.5 }}>{l}</div>
            <div className="dw-mono" style={{ fontSize: 15, fontWeight: 700, marginTop: 2 }}>{v}</div>
            {up !== undefined && <div className="dw-positive" style={{ fontSize: 9.5, marginTop: 1 }}>{up ? "↑ 12.4%" : "↓ 3.1%"}</div>}
          </div>
        ))}
      </div>
      <div className="grid grid-cols-5 gap-3">
        <div className="col-span-3" style={{ background: "var(--bg)", border: "1px solid var(--line-2)", borderRadius: 8, padding: 12, height: 120, display: "flex", alignItems: "flex-end", gap: 6 }}>{bars.map((b, i) => <div key={i} style={{ flex: 1, height: `${b}%`, background: i === bars.length - 1 ? "var(--accent)" : "#C7D1FF", borderRadius: "3px 3px 0 0" }} />)}</div>
        <div className="col-span-2" style={{ background: "var(--bg)", border: "1px solid var(--line-2)", borderRadius: 8, padding: 12, height: 120, display: "flex", alignItems: "center", justifyContent: "center" }}><div style={{ width: 72, height: 72, borderRadius: "50%", background: "conic-gradient(var(--accent) 0 38%, #8FA1FF 38% 63%, #1E8E5A 63% 82%, var(--line) 82% 100%)", position: "relative" }}><div style={{ position: "absolute", inset: 16, background: "var(--surface)", borderRadius: "50%" }} /></div></div>
      </div>
      <div style={{ marginTop: 12, background: "var(--accent-soft)", borderRadius: 8, padding: "10px 12px", fontSize: 11.5, color: "var(--accent-ink)" }}>Electronics accounts for 38% of total sales — the largest category this quarter.</div>
    </div>
  );
}

function Nav({ onUploadClick, onScroll }) {
  const [mobileOpen, setMobileOpen] = useState(false);
  return (
    <header className="dw-border dw-noprint" style={{ borderTop: "none", borderLeft: "none", borderRight: "none", position: "sticky", top: 0, zIndex: 30, background: "rgba(247,247,244,0.92)", backdropFilter: "blur(8px)" }}>
      <div style={{ maxWidth: 1180, margin: "0 auto", padding: "16px 24px", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
        <div className="flex items-center gap-2"><div style={{ width: 22, height: 22, borderRadius: 5, background: "var(--ink)", display: "flex", alignItems: "center", justifyContent: "center" }}><span className="dw-mono" style={{ color: "#fff", fontSize: 11, fontWeight: 700 }}>D</span></div><span className="dw-display" style={{ fontSize: 16 }}>DataWise</span></div>
        <nav className="hidden sm:flex items-center gap-6" style={{ fontSize: 13.5 }}>{["How it works", "Features", "Examples", "FAQ"].map((l) => <button key={l} onClick={() => onScroll(l)} className="dw-ink2 dw-focus" style={{ background: "none", border: "none", cursor: "pointer" }}>{l}</button>)}</nav>
        <div className="flex items-center gap-2"><button className="btn-primary dw-focus" style={{ padding: "9px 16px", fontSize: 13.5 }} onClick={onUploadClick}>Upload your file</button><button className="sm:hidden btn-ghost dw-focus" style={{ padding: "9px 10px" }} onClick={() => setMobileOpen((o) => !o)} aria-label="Menu">☰</button></div>
      </div>
      {mobileOpen && <div className="sm:hidden" style={{ padding: "0 24px 16px", display: "flex", flexDirection: "column", gap: 10 }}>{["How it works", "Features", "Examples", "FAQ"].map((l) => <button key={l} onClick={() => { onScroll(l); setMobileOpen(false); }} className="dw-ink2 dw-focus" style={{ background: "none", border: "none", cursor: "pointer", textAlign: "left", fontSize: 14 }}>{l}</button>)}</div>}
    </header>
  );
}

function StepTag({ children }) { return <span className="dw-mono dw-accent" style={{ fontSize: 12, fontWeight: 700 }}>{children}</span>; }

function FAQItem({ q, a }) {
  const [open, setOpen] = useState(false);
  return (
    <div className="dw-border" style={{ borderLeft: "none", borderRight: "none", borderTop: "none", padding: "18px 0" }}>
      <button onClick={() => setOpen((o) => !o)} className="dw-focus" style={{ width: "100%", display: "flex", justifyContent: "space-between", alignItems: "center", background: "none", border: "none", cursor: "pointer", textAlign: "left" }}><span style={{ fontWeight: 600, fontSize: 15 }}>{q}</span>{open ? <ChevronUp size={16} className="dw-ink3" /> : <ChevronDown size={16} className="dw-ink3" />}</button>
      {open && <p className="dw-ink2" style={{ fontSize: 14, marginTop: 10, lineHeight: 1.6, maxWidth: 640 }}>{a}</p>}
    </div>
  );
}

function LegalModal({ page, onClose }) {
  if (!page) return null;
  const content = {
    about: { title: "About DataWise", body: "DataWise turns a spreadsheet into a dashboard you can actually understand. Drop in a CSV or Excel file and it figures out what your columns mean, builds relevant charts, and points out what stands out — no configuration required. It's built for students, analysts, researchers, and small businesses who want a fast first read on their numbers." },
    privacy: { title: "Privacy", body: "DataWise processes your file in your browser whenever possible — your data doesn't need to leave your device to generate a dashboard. We don't ask for your name, email, or an account. Nothing is stored longer than it takes to build your dashboard, and closing the tab clears it." },
    terms: { title: "Terms of use", body: "DataWise is provided as-is to help you explore your own data. You're responsible for the files you upload and for how you use any insights generated. Don't upload data you don't have the right to analyze. We may update these terms as the product evolves." },
    contact: { title: "Contact", body: "Questions, feedback, or bug reports: hello@datawise.example. We read everything, even if we can't reply to all of it right away." },
  }[page];
  return (
    <div onClick={onClose} style={{ position: "fixed", inset: 0, background: "rgba(20,23,28,0.45)", zIndex: 50, display: "flex", alignItems: "center", justifyContent: "center", padding: 20 }}>
      <div onClick={(e) => e.stopPropagation()} className="dw-card dw-rise" style={{ maxWidth: 480, width: "100%", padding: 28 }}>
        <div className="flex items-start justify-between"><div className="dw-display" style={{ fontSize: 19 }}>{content.title}</div><button onClick={onClose} className="dw-focus" style={{ background: "none", border: "none", cursor: "pointer" }}><X size={18} className="dw-ink3" /></button></div>
        <p className="dw-ink2" style={{ fontSize: 14, lineHeight: 1.65, marginTop: 14 }}>{content.body}</p>
      </div>
    </div>
  );
}

/* ----------------------------------------------------------------------- */
/*  MAIN APP                                                                */
/* ----------------------------------------------------------------------- */

export default function DataWiseApp() {
  const [view, setView] = useState("landing"); // landing | processing | dashboard
  const [stageIndex, setStageIndex] = useState(0);
  const [fileMeta, setFileMeta] = useState(null);
  const [rows, setRows] = useState([]);
  const [filters, setFilters] = useState([]);
  const [granularity, setGranularity] = useState("auto");
  const [error, setError] = useState("");
  const [legalPage, setLegalPage] = useState(null);
  const [scrollTargetChart, setScrollTargetChart] = useState(null);

  const [customCharts, setCustomCharts] = useState([]);
  const [chartBuilderOpen, setChartBuilderOpen] = useState(false);
  const [editingChart, setEditingChart] = useState(null);

  const [reportModalOpen, setReportModalOpen] = useState(false);
  const [reportStage, setReportStage] = useState(null);
  const [reportPreview, setReportPreview] = useState(null);

  const uploadRef = useRef(null);
  const chartRefs = useRef({});

  const filteredRows = useMemo(() => applyFilters(rows, filters), [rows, filters]);
  const analysis = useMemo(() => (filteredRows.length ? analyzeDataset(filteredRows, granularity) : null), [filteredRows, granularity]);

  useEffect(() => {
    if (scrollTargetChart && chartRefs.current[scrollTargetChart]) { chartRefs.current[scrollTargetChart].scrollIntoView({ behavior: "smooth", block: "center" }); setScrollTargetChart(null); }
  }, [scrollTargetChart, analysis]);

  const beginProcessing = useCallback((parsedRows, meta) => {
    if (!parsedRows.length) { setError("This file doesn't contain usable data. Try saving it as CSV or XLSX and upload it again."); return; }
    const cleaned = parsedRows.filter((r) => Object.values(r).some((v) => !isEmptyCell(v)));
    if (!cleaned.length) { setError("We found the spreadsheet, but couldn't identify any meaningful columns."); return; }
    setError(""); setView("processing"); setStageIndex(0);
    let i = 0;
    const tick = () => {
      i++; setStageIndex(i);
      if (i < STAGES.length) setTimeout(tick, 260);
      else { setRows(cleaned); setFilters([]); setGranularity("auto"); setFileMeta(meta); setCustomCharts([]); setView("dashboard"); }
    };
    setTimeout(tick, 220);
  }, []);

  const handleFile = useCallback((file) => {
    setError("");
    const name = file.name.toLowerCase();
    const meta = { name: file.name, size: file.size };
    if (name.endsWith(".csv")) {
      const reader = new FileReader();
      reader.onload = (e) => Papa.parse(e.target.result, { header: true, skipEmptyLines: true, complete: (res) => beginProcessing(res.data, meta), error: () => setError("We couldn't read this file. Try saving it as CSV or XLSX and upload it again.") });
      reader.onerror = () => setError("We couldn't read this file. Try saving it as CSV or XLSX and upload it again.");
      reader.readAsText(file);
    } else if (name.endsWith(".xlsx") || name.endsWith(".xls")) {
      const reader = new FileReader();
      reader.onload = (e) => { try { const wb = XLSX.read(e.target.result, { type: "array" }); const ws = wb.Sheets[wb.SheetNames[0]]; beginProcessing(XLSX.utils.sheet_to_json(ws, { defval: "" }), meta); } catch { setError("We couldn't read this file. Try saving it as CSV or XLSX and upload it again."); } };
      reader.onerror = () => setError("We couldn't read this file. Try saving it as CSV or XLSX and upload it again.");
      reader.readAsArrayBuffer(file);
    } else setError("That file type isn't supported. Please upload a CSV, XLS, or XLSX file.");
  }, [beginProcessing]);

  const handleSample = useCallback((key) => { beginProcessing(SAMPLE_BUILDERS[key](), SAMPLE_META[key]); }, [beginProcessing]);

  const scrollTo = (label) => { const map = { "How it works": "how-it-works", Features: "features", Examples: "examples", FAQ: "faq" }; document.getElementById(map[label])?.scrollIntoView({ behavior: "smooth", block: "start" }); };
  const reset = () => { setView("landing"); setRows([]); setFilters([]); setFileMeta(null); setError(""); setCustomCharts([]); setReportPreview(null); window.scrollTo({ top: 0, behavior: "smooth" }); };
  const exportSummary = () => { if (!analysis) return; downloadText((fileMeta?.name || "dataset").replace(/\.[^.]+$/, "") + "_summary.csv", buildSummaryCSV(fileMeta, filteredRows, analysis)); };
  const exportPDF = () => window.print();

  const saveCustomChart = (cfg) => {
    setCustomCharts((cs) => {
      const exists = cs.find((c) => c.id === cfg.id);
      return exists ? cs.map((c) => (c.id === cfg.id ? cfg : c)) : [...cs, cfg];
    });
    setChartBuilderOpen(false); setEditingChart(null);
  };
  const removeCustomChart = (id) => setCustomCharts((cs) => cs.filter((c) => c.id !== id));

  const generateReport = useCallback((config) => {
    setReportModalOpen(false); setReportStage(0);
    let i = 0;
    const tick = () => {
      i++; setReportStage(i);
      if (i < REPORT_STAGES.length) setTimeout(tick, 300);
      else {
        const report = buildBusinessReport({ rows: filteredRows, analysis, config, fileMeta, customCharts, filtersActive: filters.length });
        setReportPreview(report); setReportStage(null);
      }
    };
    setTimeout(tick, 240);
  }, [filteredRows, analysis, fileMeta, customCharts, filters.length]);

  if (view === "processing") return <ProcessingOverlay stageIndex={stageIndex} />;

  if (reportPreview) {
    return <ReportPreviewPage report={reportPreview} onBack={() => setReportPreview(null)} onDownloadPDF={() => window.print()} onDownloadCSV={() => downloadText((fileMeta?.name || "report").replace(/\.[^.]+$/, "") + "_report.csv", buildReportCSV(reportPreview))} />;
  }

  if (view === "dashboard" && analysis) {
    return (
      <div className="dw">
        <Tokens />
        <LegalModal page={legalPage} onClose={() => setLegalPage(null)} />
        {chartBuilderOpen && <ChartBuilderModal columns={analysis.columns} rows={filteredRows} filters={filters} initial={editingChart} onClose={() => { setChartBuilderOpen(false); setEditingChart(null); }} onSave={saveCustomChart} />}
        {reportModalOpen && <ReportConfigModal analysis={analysis} filters={filters} customCharts={customCharts} fileMeta={fileMeta} onClose={() => setReportModalOpen(false)} onGenerate={generateReport} />}
        {reportStage !== null && <ReportProcessingOverlay stageIndex={reportStage} />}

        <header className="dw-border dw-noprint" style={{ borderTop: "none", borderLeft: "none", borderRight: "none" }}>
          <div style={{ maxWidth: 1180, margin: "0 auto", padding: "14px 24px", display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12 }}>
            <div className="flex items-center gap-2"><div style={{ width: 22, height: 22, borderRadius: 5, background: "var(--ink)", display: "flex", alignItems: "center", justifyContent: "center" }}><span className="dw-mono" style={{ color: "#fff", fontSize: 11, fontWeight: 700 }}>D</span></div><span className="dw-display" style={{ fontSize: 16 }}>DataWise</span></div>
            <div className="flex items-center gap-4 flex-wrap">
              <div className="flex items-center gap-2 flex-wrap">
                <span className="dw-toolbar-label">Analyze</span>
                <button className="btn-ghost dw-focus" style={{ padding: "7px 12px", fontSize: 12.5, display: "flex", alignItems: "center", gap: 6 }} onClick={() => { setEditingChart(null); setChartBuilderOpen(true); }}><LayoutGrid size={13} /> Create Chart</button>
                <button className="btn-ghost dw-focus" style={{ padding: "7px 12px", fontSize: 12.5, display: "flex", alignItems: "center", gap: 6 }} onClick={() => document.getElementById("explore-data-qa")?.scrollIntoView({ behavior: "smooth", block: "center" })}><MessageCircleQuestion size={13} /> Ask DataWise</button>
              </div>
              <div className="flex items-center gap-2 flex-wrap">
                <span className="dw-toolbar-label">Report</span>
                <button className="btn-accent dw-focus" style={{ padding: "7px 14px", fontSize: 12.5, display: "flex", alignItems: "center", gap: 6 }} onClick={() => setReportModalOpen(true)}><FileText size={13} /> Generate Business Report</button>
                <button className="btn-ghost dw-focus" style={{ padding: "7px 12px", fontSize: 12.5, display: "flex", alignItems: "center", gap: 6 }} onClick={exportSummary}><Download size={13} /> CSV Summary</button>
                <button className="btn-ghost dw-focus" style={{ padding: "7px 12px", fontSize: 12.5, display: "flex", alignItems: "center", gap: 6 }} onClick={exportPDF}><Printer size={13} /> Export Dashboard</button>
              </div>
              <div className="flex items-center gap-2">
                <button className="btn-ghost dw-focus" style={{ padding: "7px 10px", fontSize: 12.5, display: "flex", alignItems: "center", gap: 6 }} onClick={() => uploadRef.current?.click()}><FileSpreadsheet size={13} /> Upload another</button>
                <button className="btn-ghost dw-focus" style={{ padding: "7px 9px", fontSize: 12.5 }} onClick={reset} aria-label="Start over"><RotateCcw size={13} /></button>
              </div>
              <input ref={uploadRef} type="file" accept=".csv,.xls,.xlsx" style={{ display: "none" }} onChange={(e) => { const f = e.target.files?.[0]; if (f) handleFile(f); e.target.value = ""; }} />
            </div>
          </div>
        </header>

        <main style={{ maxWidth: 1180, margin: "0 auto", padding: "28px 24px 80px" }}>
          <div className="dw-fade-in" style={{ marginBottom: 22 }}>
            <div className="dw-display" style={{ fontSize: 20 }}>{fileMeta?.name}</div>
            <div className="dw-mono dw-ink3" style={{ fontSize: 12.5, marginTop: 3 }}>
              {filteredRows.length.toLocaleString()} of {rows.length.toLocaleString()} rows • {analysis.columns.length} columns
              {analysis.dateRangeLabel ? ` • ${analysis.dateRangeLabel}` : ""}
              {filters.length > 0 ? ` • ${filters.length} filter${filters.length === 1 ? "" : "s"} active` : ""}
            </div>
          </div>

          {error && <div className="dw-card" style={{ padding: 14, marginBottom: 20, borderColor: "var(--negative)", background: "var(--negative-soft)", color: "var(--negative)", fontSize: 13.5 }}>{error}</div>}

          <section style={{ marginBottom: 28 }}><div className="grid grid-cols-2 md:grid-cols-4 gap-3">{analysis.kpis.map((k, i) => <KPICard key={i} kpi={k} />)}</div></section>

          <section style={{ marginBottom: 28 }}>
            <div className="dw-eyebrow" style={{ marginBottom: 10 }}>What stands out</div>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-3">{analysis.insights.map((ins, i) => <InsightCard key={i} insight={ins} onView={setScrollTargetChart} />)}</div>
          </section>

          {analysis.charts.length > 0 && (
            <section style={{ marginBottom: 28 }}>
              <div className="dw-eyebrow" style={{ marginBottom: 10 }}>Charts</div>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                {analysis.charts.map((c, i) => <div key={i} ref={(el) => (chartRefs.current[c.title] = el)}><ChartCard chart={c} granularity={analysis.granularity} onGranularityChange={setGranularity} showGranularity={!!analysis.dateCol} /></div>)}
              </div>
            </section>
          )}

          <section style={{ marginBottom: 28 }}>
            <div className="flex items-center justify-between" style={{ marginBottom: 10 }}>
              <div className="dw-eyebrow">Your charts</div>
              <button onClick={() => { setEditingChart(null); setChartBuilderOpen(true); }} className="dw-focus dw-noprint" style={{ background: "none", border: "none", cursor: "pointer", color: "var(--accent)", fontSize: 12.5, fontWeight: 600, display: "flex", alignItems: "center", gap: 4 }}><Plus size={13} /> Create Chart</button>
            </div>
            {customCharts.length === 0 ? (
              <div className="dw-card" style={{ padding: 26, textAlign: "center" }}>
                <div style={{ fontWeight: 650, fontSize: 14.5, marginBottom: 6 }}>Build your own view</div>
                <p className="dw-ink3" style={{ fontSize: 13, maxWidth: 380, margin: "0 auto 14px" }}>Choose a chart and a few columns to create a visualization tailored to your question.</p>
                <button onClick={() => { setEditingChart(null); setChartBuilderOpen(true); }} className="btn-accent dw-focus" style={{ padding: "9px 16px", fontSize: 13 }}>Create Chart</button>
              </div>
            ) : (
              <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                {customCharts.map((cfg) => (
                  <ChartCard key={cfg.id} chart={computeCustomChart(cfg, filteredRows, analysis.columns)} custom onEdit={() => { setEditingChart(cfg); setChartBuilderOpen(true); }} onRemove={() => removeCustomChart(cfg.id)} />
                ))}
              </div>
            )}
          </section>

          <section style={{ marginBottom: 28 }}><ExploreData rows={filteredRows} analysis={analysis} /></section>

          <section style={{ marginBottom: 28 }}>
            <div className="dw-eyebrow" style={{ marginBottom: 10 }}>Data quality</div>
            <DataQuality quality={analysis.quality} rowCount={filteredRows.length} />
          </section>

          <section>
            <div className="dw-eyebrow" style={{ marginBottom: 10 }}>Explore the data</div>
            <DataExplorer rows={filteredRows} allRows={rows} columns={analysis.columns} filters={filters} setFilters={setFilters} />
          </section>
        </main>

        <footer className="dw-border dw-noprint" style={{ borderBottom: "none", borderLeft: "none", borderRight: "none", padding: "24px", textAlign: "center" }}>
          <div className="flex items-center justify-center gap-4 flex-wrap dw-ink3" style={{ fontSize: 12.5 }}>{["about", "privacy", "terms", "contact"].map((p) => <button key={p} onClick={() => setLegalPage(p)} className="dw-focus" style={{ background: "none", border: "none", cursor: "pointer", color: "inherit" }}>{titleCase(p)}</button>)}</div>
        </footer>
      </div>
    );
  }

  /* ------------------------------- LANDING ------------------------------- */
  return (
    <div className="dw">
      <Tokens />
      <LegalModal page={legalPage} onClose={() => setLegalPage(null)} />
      <Nav onUploadClick={() => document.getElementById("upload-section")?.scrollIntoView({ behavior: "smooth" })} onScroll={scrollTo} />

      <section className="dw-grid-bg" style={{ padding: "64px 24px 40px" }}>
        <div style={{ maxWidth: 1180, margin: "0 auto" }} className="grid grid-cols-1 lg:grid-cols-2 gap-12 items-center">
          <div className="dw-rise">
            <div className="dw-eyebrow" style={{ marginBottom: 14 }}>A1 · SPREADSHEET → DASHBOARD</div>
            <h1 className="dw-display" style={{ fontSize: 42, lineHeight: 1.08, marginBottom: 18 }}>Your spreadsheet has a story. DataWise helps you see it.</h1>
            <p className="dw-ink2" style={{ fontSize: 16.5, lineHeight: 1.6, marginBottom: 26, maxWidth: 460 }}>Upload a CSV or Excel file and get a clear, interactive dashboard with useful insights in seconds.</p>
            <div className="flex items-center gap-3 flex-wrap">
              <button className="btn-accent dw-focus" style={{ padding: "13px 22px", fontSize: 14.5, display: "flex", alignItems: "center", gap: 8 }} onClick={() => document.getElementById("upload-section")?.scrollIntoView({ behavior: "smooth" })}>Upload a file <ArrowRight size={16} /></button>
              <button className="btn-ghost dw-focus" style={{ padding: "13px 22px", fontSize: 14.5 }} onClick={() => handleSample("ecommerce")}>See an example</button>
            </div>
            <div className="dw-ink3" style={{ fontSize: 12.5, marginTop: 16 }}>No signup • No installation • Your analysis starts immediately</div>
          </div>
          <MiniDashboardPreview />
        </div>
      </section>

      <section id="upload-section" style={{ padding: "20px 24px 60px" }}><div style={{ maxWidth: 720, margin: "0 auto" }}><UploadArea onFile={handleFile} onSample={handleSample} error={error} /></div></section>

      <section id="how-it-works" style={{ padding: "20px 24px 70px" }}>
        <div style={{ maxWidth: 1180, margin: "0 auto" }}>
          <div className="dw-eyebrow" style={{ marginBottom: 10 }}>How it works</div>
          <h2 className="dw-display" style={{ fontSize: 28, marginBottom: 36 }}>Four steps. No configuration.</h2>
          <div className="grid grid-cols-1 md:grid-cols-4 gap-6">
            {[
              { tag: "A1", title: "Upload", body: "Drop in a CSV or Excel file. DataWise reads it immediately — no template or setup required." },
              { tag: "A2", title: "Analyze", body: "Columns are classified as dates, numbers, categories, or IDs, with data-quality checks run automatically." },
              { tag: "A3", title: "Explore", body: "A dashboard appears with KPIs, curated charts, and written insights you can filter, sort, and build on." },
              { tag: "A4", title: "Report", body: "Build your own charts, ask questions in plain language, and generate a business report when you're ready." },
            ].map((s, i) => <div key={i} className="dw-card" style={{ padding: 22 }}><StepTag>{s.tag}</StepTag><div className="dw-display" style={{ fontSize: 18, marginTop: 10, marginBottom: 8 }}>{s.title}</div><p className="dw-ink2" style={{ fontSize: 14, lineHeight: 1.6 }}>{s.body}</p></div>)}
          </div>
        </div>
      </section>

      <section id="features" className="dw-surface" style={{ padding: "70px 24px", borderTop: "1px solid var(--line)", borderBottom: "1px solid var(--line)" }}>
        <div style={{ maxWidth: 1180, margin: "0 auto" }}>
          <div className="dw-eyebrow" style={{ marginBottom: 10 }}>Features</div>
          <h2 className="dw-display" style={{ fontSize: 28, marginBottom: 36 }}>Everything a first look at your data needs.</h2>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-5">
            {[
              { title: "Automatic KPIs", body: "Totals, averages, and shares are picked based on what your columns actually contain." },
              { title: "Date-aware trends", body: "DataWise chooses a sensible daily, weekly, monthly, or quarterly view based on your date range." },
              { title: "Curated charts", body: "Line, bar, scatter, and distribution charts chosen for the relationships in your data." },
              { title: "Written insights", body: "Short, plain-language notes on trends, leaders, and unusual values, grounded in your actual numbers." },
              { title: "Ask questions", body: "Click a suggested question or type your own — answers are calculated from your dataset, not invented." },
              { title: "Build your own charts", body: "Choose fields, aggregation, and chart type, and add the result straight to your dashboard." },
              { title: "Business reports", body: "Turn your analysis into a structured report with findings, trends, and suggested actions." },
              { title: "Filterable explorer", body: "Search, sort, and filter your rows by column type — numeric ranges, categories, date ranges, and text." },
              { title: "Private by default", body: "Files are processed in your browser whenever possible. No account, no email, nothing retained." },
            ].map((f, i) => <div key={i} style={{ padding: "6px 0" }}><div style={{ fontWeight: 650, fontSize: 15, marginBottom: 6 }}>{f.title}</div><p className="dw-ink2" style={{ fontSize: 13.5, lineHeight: 1.6 }}>{f.body}</p></div>)}
          </div>
        </div>
      </section>

      <section id="examples" style={{ padding: "70px 24px" }}>
        <div style={{ maxWidth: 1180, margin: "0 auto" }}>
          <div className="dw-eyebrow" style={{ marginBottom: 10 }}>Examples</div>
          <h2 className="dw-display" style={{ fontSize: 28, marginBottom: 12 }}>See DataWise in action</h2>
          <p className="dw-ink2" style={{ fontSize: 14.5, marginBottom: 30, maxWidth: 560 }}>Don't have a file handy? Try one of these sample datasets to see the full dashboard experience right away.</p>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-5">
            {Object.entries(SAMPLE_META).map(([key, s]) => (
              <button key={key} onClick={() => handleSample(key)} className="dw-card dw-focus" style={{ padding: 20, textAlign: "left", cursor: "pointer", border: "1px solid var(--line)" }}>
                <div className="flex items-center justify-between"><div style={{ fontWeight: 650, fontSize: 15 }}>{s.label}</div><ArrowUpRight size={15} className="dw-ink3" /></div>
                <p className="dw-ink2" style={{ fontSize: 13, marginTop: 8, lineHeight: 1.55 }}>{s.blurb}</p>
                <span className="dw-accent" style={{ fontSize: 12.5, fontWeight: 600, marginTop: 12, display: "inline-block" }}>Explore example →</span>
              </button>
            ))}
          </div>
        </div>
      </section>

      <section className="dw-surface" style={{ padding: "70px 24px", borderTop: "1px solid var(--line)", borderBottom: "1px solid var(--line)" }}>
        <div style={{ maxWidth: 1180, margin: "0 auto" }} className="grid grid-cols-1 md:grid-cols-2 gap-10 items-center">
          <div>
            <div className="dw-eyebrow" style={{ marginBottom: 10 }}>Privacy</div>
            <h2 className="dw-display" style={{ fontSize: 26, marginBottom: 14 }}>Your data stays yours.</h2>
            <p className="dw-ink2" style={{ fontSize: 14.5, lineHeight: 1.65, marginBottom: 14 }}>DataWise doesn't ask for your name, email, or an account. Files are read and analyzed in your browser whenever possible, so your spreadsheet doesn't need to leave your device to become a dashboard.</p>
            <p className="dw-ink2" style={{ fontSize: 14.5, lineHeight: 1.65 }}>Business reports and custom charts are built from the same locally processed data — nothing is uploaded to generate them.</p>
          </div>
          <div className="dw-card" style={{ padding: 24 }}>
            {["No account or signup required", "No name, email, or phone number collected", "Processing happens in your browser", "Reports and charts never leave your session"].map((text, i) => <div key={i} className="flex items-center gap-3" style={{ padding: "10px 0", borderBottom: i < 3 ? "1px solid var(--line-2)" : "none" }}><CheckCircle2 size={16} color="var(--positive)" /><span style={{ fontSize: 13.5 }}>{text}</span></div>)}
          </div>
        </div>
      </section>

      <section id="faq" style={{ padding: "70px 24px" }}>
        <div style={{ maxWidth: 720, margin: "0 auto" }}>
          <div className="dw-eyebrow" style={{ marginBottom: 10 }}>FAQ</div>
          <h2 className="dw-display" style={{ fontSize: 28, marginBottom: 8 }}>Questions people ask</h2>
          <div style={{ marginTop: 20 }}>
            <FAQItem q="What file types are supported?" a="CSV, XLS, and XLSX files. If a file won't read, try re-saving it as CSV and uploading again." />
            <FAQItem q="Do I need an account?" a="No. You can upload a file and see your dashboard immediately, with no signup or login." />
            <FAQItem q="Is DataWise free?" a="Yes. There's no paywall, trial period, or usage limit for building a dashboard, chart, or report from your file." />
            <FAQItem q="How does analysis work?" a="DataWise inspects each column's values in your browser, classifies them as dates, numbers, categories, or IDs, and builds KPIs, charts, and insights from that structure." />
            <FAQItem q="Is my data uploaded anywhere?" a="Your file is processed in your browser whenever possible. It isn't retained after your session ends." />
            <FAQItem q="Can I build my own charts?" a="Yes — use Create Chart on the dashboard to choose a chart type, columns, and aggregation, with a live preview as you go." />
            <FAQItem q="Can I generate a report?" a="Yes — Generate Business Report turns your current analysis into a structured report with an executive summary, KPIs, trends, findings, and suggested actions, which you can preview and export." />
            <FAQItem q="Can I export my dashboard or report?" a="Yes — download a CSV summary of your metrics, or use the PDF export to print a clean copy of the dashboard or report." />
            <FAQItem q="Can DataWise analyze dates?" a="Yes. When a date column is detected, DataWise automatically groups your data by day, week, month, or quarter depending on the date range." />
            <FAQItem q="How are insights and reports generated?" a="Everything is calculated directly from your data in the browser — trends, leading categories, and findings are computed, never invented." />
          </div>
        </div>
      </section>

      <section style={{ padding: "70px 24px 90px" }}>
        <div className="dw-card" style={{ maxWidth: 1180, margin: "0 auto", padding: "48px 32px", textAlign: "center", background: "var(--ink)", border: "none" }}>
          <h2 className="dw-display" style={{ fontSize: 28, color: "#fff", marginBottom: 12 }}>Turn your spreadsheet into something you can understand.</h2>
          <p style={{ color: "#B9BEC9", fontSize: 14.5, marginBottom: 26 }}>Upload your data. Explore what matters.</p>
          <button className="btn-accent dw-focus" style={{ padding: "13px 26px", fontSize: 14.5, display: "inline-flex", alignItems: "center", gap: 8 }} onClick={() => document.getElementById("upload-section")?.scrollIntoView({ behavior: "smooth" })}>Upload a file <ArrowRight size={16} /></button>
        </div>
      </section>

      <footer className="dw-border" style={{ borderBottom: "none", borderLeft: "none", borderRight: "none", padding: "32px 24px" }}>
        <div style={{ maxWidth: 1180, margin: "0 auto" }} className="flex items-center justify-between flex-wrap gap-4">
          <div><div className="flex items-center gap-2"><div style={{ width: 20, height: 20, borderRadius: 5, background: "var(--ink)", display: "flex", alignItems: "center", justifyContent: "center" }}><span className="dw-mono" style={{ color: "#fff", fontSize: 10, fontWeight: 700 }}>D</span></div><span className="dw-display" style={{ fontSize: 14 }}>DataWise</span></div><p className="dw-ink3" style={{ fontSize: 12, marginTop: 6, maxWidth: 260 }}>Turn your spreadsheet into something you can understand.</p></div>
          <div className="flex items-center gap-4 flex-wrap dw-ink3" style={{ fontSize: 12.5 }}>
            <button onClick={() => scrollTo("How it works")} className="dw-focus" style={{ background: "none", border: "none", cursor: "pointer", color: "inherit" }}>How it works</button>
            <button onClick={() => scrollTo("Features")} className="dw-focus" style={{ background: "none", border: "none", cursor: "pointer", color: "inherit" }}>Features</button>
            <button onClick={() => scrollTo("FAQ")} className="dw-focus" style={{ background: "none", border: "none", cursor: "pointer", color: "inherit" }}>FAQ</button>
            {["about", "privacy", "terms", "contact"].map((p) => <button key={p} onClick={() => setLegalPage(p)} className="dw-focus" style={{ background: "none", border: "none", cursor: "pointer", color: "inherit" }}>{titleCase(p)}</button>)}
          </div>
        </div>
      </footer>
    </div>
  );
}
