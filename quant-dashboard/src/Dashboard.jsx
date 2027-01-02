import { useState, useMemo, useEffect, useRef } from 'react'
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer,
  LineChart, Line, Cell, ReferenceLine, Legend, AreaChart, Area,
} from 'recharts'
import ExcelJS from 'exceljs'
import { saveAs } from 'file-saver'
import { jsPDF } from 'jspdf'
import autoTable from 'jspdf-autotable'
import html2canvas from 'html2canvas'
import { RAW } from './data'

// ── CASH STRATEGY DETECTION ────────────────────────────────────────────────────
const CASH_STRATEGIES = ["CASH", "ETF", "NA"];
function isCashStrategy(r) {
  const seg = (r.segment || "").trim().toUpperCase();
  const s = (r.strategy || "").trim().toUpperCase();
  return seg === "CASH" || seg === "ETF" || 
         CASH_STRATEGIES.includes(s) ||
         r.name.toLowerCase().includes("cash") ||
         r.name.toLowerCase().includes("etf");
}

// ── COMPUTED DATA ─────────────────────────────────────────────────────────────
// Annualized ROI = Q1 ROI x 4 (3 months elapsed → x4 to project full year)
const MONTHS_ELAPSED = 3;
const ANN_FACTOR = 12 / MONTHS_ELAPSED; // 4

function enrichRow(r) {
const apr_roi = r.apr_roi / 100;
const may_roi = r.may_roi / 100;
const jun_roi = r.jun_roi / 100;
const jul_roi = (r.jul_roi || 0) / 100;
const aug_roi = (r.aug_roi || 0) / 100;
const sep_roi = (r.sep_roi || 0) / 100;
const oct_roi = (r.oct_roi || 0) / 100;
const nov_roi = (r.nov_roi || 0) / 100;
const dec_roi = (r.dec_roi || 0) / 100;
const jan_roi = (r.jan_roi || 0) / 100;
const feb_roi = (r.feb_roi || 0) / 100;
const mar_roi = (r.mar_roi || 0) / 100;
const jul = r.jul || 0, aug = r.aug || 0, sep = r.sep || 0;
const oct = r.oct || 0, nov = r.nov || 0, dec = r.dec || 0;
const jan = r.jan || 0, feb = r.feb || 0, mar = r.mar || 0;
const q1 = r.apr + r.may + r.jun;
const q1_roi = apr_roi + may_roi + jun_roi;
const q2 = jul + aug + sep;
const q2_roi = jul_roi + aug_roi + sep_roi;
const q3 = oct + nov + dec;
const q3_roi = oct_roi + nov_roi + dec_roi;
const q4 = jan + feb + mar;
const q4_roi = jan_roi + feb_roi + mar_roi;
// Yearly (FY) = every quarter of the year. All four sheets now exist.
const year = q1 + q2 + q3 + q4;
const year_roi = q1_roi + q2_roi + q3_roi + q4_roi;
const ann_roi = q1_roi * ANN_FACTOR;   // annualized off the completed Q1 run-rate
const ann_pnl = q1 * ANN_FACTOR;
const strategy = (r.strategy || "").trim().toUpperCase();
return { ...r, strategy, apr_roi, may_roi, jun_roi, jul, aug, sep, jul_roi, aug_roi, sep_roi,
  oct, nov, dec, oct_roi, nov_roi, dec_roi,
  jan, feb, mar, jan_roi, feb_roi, mar_roi,
  q1, q1_roi, q2, q2_roi, q3, q3_roi, q4, q4_roi, year, year_roi, ann_roi, ann_pnl, isCash: isCashStrategy({ ...r, strategy }) };
}

const DATA_ALL = RAW.map(enrichRow);
const DATA_CASH = DATA_ALL.filter(r => r.isCash);
const DATA = DATA_ALL.filter(r => !r.isCash);

// Month configs
const MONTHS = [
{ key: "apr", label: "April 2026", roi_key: "apr_roi", color: "#4ade80" },
{ key: "may", label: "May 2026", roi_key: "may_roi", color: "#facc15" },
{ key: "jun", label: "June 2026", roi_key: "jun_roi", color: "#38bdf8" },
];

// Every FY month we hold data for, in calendar order. `cal` is the JS month
// index (0=Jan) used to pick the "current month" KPI tile. Jan–Mar belong to
// the NEXT calendar year, so their `cal` wraps round to 0–2.
const FY_MONTHS = [
{ key: "apr", label: "April",     short: "Apr", cal: 3, q: "q1" },
{ key: "may", label: "May",       short: "May", cal: 4, q: "q1" },
{ key: "jun", label: "June",      short: "Jun", cal: 5, q: "q1" },
{ key: "jul", label: "July",      short: "Jul", cal: 6, q: "q2" },
{ key: "aug", label: "August",    short: "Aug", cal: 7, q: "q2" },
{ key: "sep", label: "September", short: "Sep", cal: 8, q: "q2" },
{ key: "oct", label: "October",   short: "Oct", cal: 9,  q: "q3" },
{ key: "nov", label: "November",  short: "Nov", cal: 10, q: "q3" },
{ key: "dec", label: "December",  short: "Dec", cal: 11, q: "q3" },
{ key: "jan", label: "January",   short: "Jan", cal: 0,  q: "q4" },
{ key: "feb", label: "February",  short: "Feb", cal: 1,  q: "q4" },
{ key: "mar", label: "March",     short: "Mar", cal: 2,  q: "q4" },
];

// Quarter tiles in the KPI row. Clicking one opens the monthly-split popup.
// "fy" is the roll-up and spans every month above.
const QUARTERS = [
{ id: "q1", label: "Q1", span: "Apr–Jun", months: ["apr", "may", "jun"] },
{ id: "q2", label: "Q2", span: "Jul–Sep", months: ["jul", "aug", "sep"] },
{ id: "q3", label: "Q3", span: "Oct–Dec", months: ["oct", "nov", "dec"] },
{ id: "q4", label: "Q4", span: "Jan–Mar", months: ["jan", "feb", "mar"] },
];
const QUARTER_BY_ID = { ...Object.fromEntries(QUARTERS.map(q => [q.id, q])),
fy: { id: "fy", label: "FY (YTD)", span: "Apr–Mar", months: FY_MONTHS.map(m => m.key) } };

// Per-month roll-up for any set of accounts. ROI uses the population's own fund
// as the denominator, so the same helper serves the F&O row and the Cash tab.
const monthAgg = (rows, totalFund) => {
const out = {};
FY_MONTHS.forEach(m => {
  const pnl = rows.reduce((s, r) => s + (r[m.key] || 0), 0);
  out[m.key] = {
    pnl,
    roi: totalFund > 0 ? pnl / (totalFund * 1e7) : 0,
    winners: rows.filter(r => (r[m.key] || 0) > 0).length,
    losers: rows.filter(r => (r[m.key] || 0) < 0).length,
    hasData: rows.some(r => (r[m.key] || 0) !== 0),
  };
});
return out;
};

// Contents of a quarter card's dropdown, derived from a monthAgg map.
const buildQuarterDetail = (id, byMonth, totalFund) => {
if (!id) return null;
const q = QUARTER_BY_ID[id];
const rows = q.months.map(k => ({ ...FY_MONTHS.find(m => m.key === k), ...byMonth[k] }));
const pnl = rows.reduce((s, r) => s + r.pnl, 0);
const live = rows.filter(r => r.hasData);
return {
  q, rows, pnl,
  roi: totalFund > 0 ? pnl / (totalFund * 1e7) : 0,
  peak: Math.max(1, ...rows.map(r => Math.abs(r.pnl))),
  best:  live.length ? live.reduce((a, b) => (b.pnl > a.pnl ? b : a)) : null,
  worst: live.length ? live.reduce((a, b) => (b.pnl < a.pnl ? b : a)) : null,
  pending: rows.filter(r => !r.hasData),
};
};

// Latest month carrying numbers; falls back to the calendar month so a freshly
// rolled month shows as zero rather than pinning to the previous one.
const latestMonth = (byMonth) => {
const withData = [...FY_MONTHS].reverse().find(m => byMonth[m.key].hasData);
if (withData) return withData;
const cal = new Date().getMonth();
return FY_MONTHS.find(m => m.cal === cal) || FY_MONTHS[FY_MONTHS.length - 1];
};

const fmt = (n) => {
if (Math.abs(n) >= 1e7) return `₹${(n/1e7).toFixed(2)}Cr`;
if (Math.abs(n) >= 1e5) return `₹${(n/1e5).toFixed(2)}L`;
if (Math.abs(n) >= 1e3) return `₹${(n/1e3).toFixed(1)}K`;
return `₹${n.toLocaleString("en-IN")}`;
};
// Fund is in Crores: display as ₹X.XXCr or ₹XL (if < 1Cr)
const fmtFund = (cr) => cr >= 1 ? `₹${cr.toFixed(2)}Cr` : `₹${(cr*100).toFixed(0)}L`;
const fmtROI = (n) => `${(n*100).toFixed(2)}%`;
const fmtSign = (n) => n >= 0 ? `+${fmt(n)}` : fmt(n);

// ── COLORS ─────────────────────────────────────────────────────────────────────
const ACCENT = "var(--accent)";
// Chart series hue. The app's --accent (#00e5ff) sits above the dark-mode OKLCH
// lightness band and blooms on the near-black card, so plotted marks use this
// step instead — it clears the lightness band, the chroma floor and WCAG
// contrast against BOTH the dark (#0d1526) and light (#ffffff) chart surfaces.
const SERIES = "#0ea5c9";
const POS = "var(--pos)";
const NEG = "var(--neg)";
const BG = "var(--bg)";
const CARD = "var(--card)";
const BORDER = "var(--border)";

// ── COMPONENTS ────────────────────────────────────────────────────────────────

// `onClick` turns the card into a toggle: it grows a hover lift and a caret that
// flips when `open`. `dropdown` is the panel that unfolds beneath the card — the
// quarter tiles use it to show their monthly split in place.
const StatCard = ({ label, value, sub, color, onClick, hint, open, dropdown }) => {
const ddRef = useRef(null);
// The panel hangs off the card's left edge, which overflows the viewport when
// the card sits in the last grid column. Right-align it in that case.
useEffect(() => {
  const el = ddRef.current;
  if (!open || !el) return;
  const fit = () => {
    el.style.left = "0px"; el.style.right = "auto";
    if (el.getBoundingClientRect().right > window.innerWidth - 12) {
      el.style.left = "auto"; el.style.right = "0px";
    }
  };
  fit();
  window.addEventListener("resize", fit);
  return () => window.removeEventListener("resize", fit);
}, [open]);
return (
<div onClick={onClick} role={onClick ? "button" : undefined} tabIndex={onClick ? 0 : undefined}
    aria-expanded={onClick ? !!open : undefined} data-kpi-card={onClick ? "1" : undefined}
    onKeyDown={onClick ? (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); onClick(); } } : undefined}
    onMouseEnter={onClick ? (e) => { e.currentTarget.style.transform = "translateY(-2px)";
        e.currentTarget.style.boxShadow = "0 8px 20px rgba(0,0,0,0.18)"; } : undefined}
    onMouseLeave={onClick ? (e) => { e.currentTarget.style.transform = "none";
        e.currentTarget.style.boxShadow = "none"; } : undefined}
    style={{ background: CARD, border: `1px solid ${open ? (color || ACCENT) : BORDER}`, borderRadius: 12,
    padding: "18px 22px" , borderTop: `3px solid ${color || ACCENT}`,
    cursor: onClick ? "pointer" : "default", position: "relative",
    transition: "transform 0.15s ease, box-shadow 0.15s ease, border-color 0.15s ease", outline: "none",
    zIndex: open ? 60 : "auto" }}>
    <div style={{ color: "var(--muted)" , fontSize: 11, fontWeight: 700, letterSpacing: 2, textTransform: "uppercase" ,
        marginBottom: 6, paddingRight: onClick ? 16 : 0 }}>{label}</div>
    <div style={{ color: color || "var(--text)" , fontSize: 24, fontWeight: 800, fontFamily: "'DM Mono', monospace" }}>{value}
    </div>
    {sub && <div style={{ color: "var(--muted2)" , fontSize: 12, marginTop: 4 }}>{sub}</div>}
    {onClick && (
    <div className="no-print" style={{ position: "absolute", top: 13, right: 14,
        color: open ? (color || ACCENT) : "var(--muted2)", fontSize: 11, lineHeight: 1,
        transform: open ? "rotate(180deg)" : "none", transition: "transform 0.18s ease, color 0.15s ease" }}
        title={hint || "View monthly split"}>▼</div>
    )}
    {onClick && hint && (
    <div className="no-print" style={{ color: color || ACCENT, fontSize: 10, fontWeight: 700, letterSpacing: 0.6,
        marginTop: 8, opacity: 0.85, textTransform: "uppercase" }}>{open ? "Hide months" : hint}</div>
    )}
    {open && dropdown && (
    <div className="no-print" ref={ddRef} onClick={(e) => e.stopPropagation()}
        style={{ position: "absolute", top: "calc(100% + 8px)", left: 0, minWidth: 320, width: "max-content",
        maxWidth: "min(420px, 78vw)", background: CARD, border: `1px solid ${color || ACCENT}`, borderRadius: 12,
        boxShadow: "0 18px 38px rgba(0,0,0,0.35)", padding: "14px 16px", zIndex: 70, cursor: "default",
        transformOrigin: "top left", animation: "kpiDropOpen 0.16s ease-out" }}>
        <style>{`
          @keyframes kpiDropOpen {
            from { opacity: 0; transform: translateY(-6px); }
            to { opacity: 1; transform: translateY(0); }
          }
        `}</style>
        {dropdown}
    </div>
    )}
</div>
);
};

// Monthly split shown inside a quarter card's dropdown. `detail` comes from the
// `quarterDetail` memo; month ROI uses total AUM, matching the KPI cards.
const QuarterMonths = ({ detail, totalFund }) => (
<div>
    <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", gap: 10,
        paddingBottom: 10, marginBottom: 10, borderBottom: `1px solid ${BORDER}` }}>
        <div style={{ color: "var(--muted)", fontSize: 10, fontWeight: 700, letterSpacing: 1.2,
            textTransform: "uppercase" }}>{detail.q.label} · {detail.q.span}</div>
        <div style={{ color: detail.pnl >= 0 ? POS : NEG, fontSize: 13, fontWeight: 800,
            fontFamily: "'DM Mono', monospace" }}>{fmtSign(detail.pnl)}
            <span style={{ color: "var(--muted2)", fontSize: 10, fontWeight: 600, marginLeft: 6 }}>
                {fmtROI(detail.roi)}</span></div>
    </div>

    <div style={{ display: "flex", flexDirection: "column", gap: 9 }}>
        {detail.rows.map(m => {
        const c = m.pnl >= 0 ? POS : NEG;
        const pct = Math.round((Math.abs(m.pnl) / detail.peak) * 100);
        return (
        <div key={m.key} style={{ opacity: m.hasData ? 1 : 0.55 }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", gap: 10 }}>
                <div style={{ display: "flex", alignItems: "baseline", gap: 6 }}>
                    <span style={{ color: "var(--text)", fontSize: 12, fontWeight: 700 }}>{m.label}</span>
                    {m.hasData && detail.best && m.key === detail.best.key && (
                        <span style={{ fontSize: 8, fontWeight: 800, letterSpacing: 0.6, color: POS,
                            border: `1px solid ${POS}`, borderRadius: 3, padding: "0 4px" }}>BEST</span>)}
                    {m.hasData && detail.worst && m.key === detail.worst.key
                        && detail.best && detail.worst.key !== detail.best.key && (
                        <span style={{ fontSize: 8, fontWeight: 800, letterSpacing: 0.6, color: NEG,
                            border: `1px solid ${NEG}`, borderRadius: 3, padding: "0 4px" }}>WORST</span>)}
                    {!m.hasData && (
                        <span style={{ fontSize: 8, fontWeight: 800, letterSpacing: 0.6, color: "var(--muted2)",
                            border: `1px solid ${BORDER}`, borderRadius: 3, padding: "0 4px" }}>PENDING</span>)}
                </div>
                <div style={{ display: "flex", alignItems: "baseline", gap: 8, whiteSpace: "nowrap" }}>
                    <span style={{ color: m.hasData ? c : "var(--muted2)", fontSize: 13, fontWeight: 800,
                        fontFamily: "'DM Mono', monospace" }}>{m.hasData ? fmtSign(m.pnl) : "—"}</span>
                    {m.hasData && (
                    <span style={{ color: "var(--muted2)", fontSize: 10 }}>{fmtROI(m.roi)}</span>
                    )}
                </div>
            </div>
            <div style={{ height: 5, background: BORDER, borderRadius: 3, marginTop: 6, overflow: "hidden" }}>
                <div style={{ width: `${pct}%`, height: "100%", background: c, borderRadius: 3 }} />
            </div>
            {m.hasData && (
            <div style={{ color: "var(--muted2)", fontSize: 10, marginTop: 4 }}>
                {m.winners} winners · {m.losers} losers</div>
            )}
        </div>
        );
        })}
    </div>

    <div style={{ color: "var(--muted2)", fontSize: 10, marginTop: 11, paddingTop: 9,
        borderTop: `1px solid ${BORDER}` }}>
        ROI on {fmtFund(totalFund)} AUM
        {detail.pending.length > 0 && ` · ${detail.pending.map(m => m.short).join(", ")} not booked yet`}
    </div>
</div>
);

// Small per-sheet "Export to Excel" button (used at the top of each tab)
const ExportBtn = ({ onClick, label, icon, title }) => (
  <button onClick={onClick} title={title || "Download this sheet as a styled Excel file"}
    style={{ display: "inline-flex", alignItems: "center", gap: 6,
      background: "rgba(0, 229, 255, 0.1)", border: `1px solid ${ACCENT}`, color: ACCENT,
      borderRadius: 8, padding: "7px 14px", cursor: "pointer", fontSize: 12, fontWeight: 700,
      whiteSpace: "nowrap", outline: "none" }}
    onMouseEnter={(e) => { e.currentTarget.style.background = ACCENT; e.currentTarget.style.color = "#000"; }}
    onMouseLeave={(e) => { e.currentTarget.style.background = "rgba(0, 229, 255, 0.1)"; e.currentTarget.style.color = ACCENT; }}>
    <span style={{ fontSize: 13 }}>{icon || "📥"}</span> {label || "Export to Excel"}
  </button>
);

const CustomTooltip = ({ active, payload, label }) => {
if (!active || !payload?.length) return null;
return (
<div style={{ background: "var(--tooltip-bg)" , border: `1px solid ${BORDER}`, borderRadius: 8, padding: "10px 14px" , fontSize:
    12, color: "var(--axis)" }}>
    <div style={{ color: ACCENT, fontWeight: 700, marginBottom: 4 }}>{label}</div>
    {payload.map((p, i) => (
    <div key={i} style={{ color: p.value>= 0 ? POS : NEG }}>
        {p.name}: {p.name.includes("ROI") ? fmtROI(p.value) : fmt(p.value)}
    </div>
    ))}
</div>
);
};

// ── MAIN ──────────────────────────────────────────────────────────────────────
const EXPORT_COLUMNS = [
  { key: "code", label: "Account Code", align: "left" },
  { key: "name", label: "Account Name", align: "left" },
  { key: "strategy", label: "Strategy", align: "left" },
  { key: "fund", label: "Fund (Cr)", align: "right", numFmt: "₹#,##0.00 \"Cr\"" },
  { key: "apr", label: "April P&L", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "apr_roi", label: "April ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "may", label: "May P&L", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "may_roi", label: "May ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "jun", label: "June P&L", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "jun_roi", label: "June ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "q1", label: "Q1 Net P&L", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "q1_roi", label: "Q1 Net ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "jul", label: "July P&L", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "jul_roi", label: "July ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "aug", label: "August P&L", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "aug_roi", label: "August ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "sep", label: "September P&L", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "sep_roi", label: "September ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "q2", label: "Q2 Net P&L", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "q2_roi", label: "Q2 Net ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "oct", label: "October P&L", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "oct_roi", label: "October ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "nov", label: "November P&L", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "nov_roi", label: "November ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "dec", label: "December P&L", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "dec_roi", label: "December ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "q3", label: "Q3 Net P&L", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "q3_roi", label: "Q3 Net ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "jan", label: "January P&L", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "jan_roi", label: "January ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "feb", label: "February P&L", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "feb_roi", label: "February ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "mar", label: "March P&L", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "mar_roi", label: "March ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "q4", label: "Q4 Net P&L", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "q4_roi", label: "Q4 Net ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "year", label: "FY P&L (YTD)", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "year_roi", label: "FY ROI (YTD)", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
  { key: "ann_pnl", label: "Ann. P&L (Projected)", align: "right", numFmt: "+₹#,##,##0;-₹#,##,##0;\"—\"", colorCode: true },
  { key: "ann_roi", label: "Ann. ROI", align: "right", numFmt: "+0.00%;-0.00%;0.00%", colorCode: true },
];

// ── PER-SHEET EXPORT COLUMN SETS ────────────────────────────────────────────
const PNL_FMT  = "+₹#,##,##0;-₹#,##,##0;\"—\"";
const ROI_FMT  = "+0.00%;-0.00%;0.00%";
const FUND_FMT = "₹#,##0.00 \"Cr\"";

// Full per-account breakdown (used by User Performance, Quarter Summary, Cash)
const COLS_ACCOUNT_FULL = [
  { key: "code", label: "Code", align: "left" },
  { key: "name", label: "Name", align: "left" },
  { key: "strategy", label: "Strategy", align: "left" },
  { key: "fund", label: "Fund (Cr)", align: "right", numFmt: FUND_FMT },
  { key: "apr", label: "Apr P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "apr_roi", label: "Apr ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
  { key: "may", label: "May P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "may_roi", label: "May ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
  { key: "jun", label: "Jun P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "jun_roi", label: "Jun ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
  { key: "q1", label: "Q1 P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "q1_roi", label: "Q1 ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
  { key: "jul", label: "Jul P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "jul_roi", label: "Jul ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
  { key: "aug", label: "Aug P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "aug_roi", label: "Aug ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
  { key: "sep", label: "Sep P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "sep_roi", label: "Sep ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
  { key: "q2", label: "Q2 P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "q2_roi", label: "Q2 ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
  { key: "oct", label: "Oct P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "oct_roi", label: "Oct ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
  { key: "nov", label: "Nov P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "nov_roi", label: "Nov ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
  { key: "dec", label: "Dec P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "dec_roi", label: "Dec ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
  { key: "q3", label: "Q3 P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "q3_roi", label: "Q3 ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
  { key: "jan", label: "Jan P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "jan_roi", label: "Jan ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
  { key: "feb", label: "Feb P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "feb_roi", label: "Feb ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
  { key: "mar", label: "Mar P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "mar_roi", label: "Mar ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
  { key: "q4", label: "Q4 P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "q4_roi", label: "Q4 ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
  { key: "year", label: "FY P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "year_roi", label: "FY ROI", align: "right", numFmt: ROI_FMT, colorCode: true },
];

// Strategy aggregate table (roi here is already a ×100 percentage number)
const COLS_STRATEGY = [
  { key: "strategy", label: "Strategy", align: "left" },
  { key: "count", label: "Accounts", align: "right", numFmt: "0" },
  { key: "fund", label: "Fund (Cr)", align: "right", numFmt: "#,##0.00" },
  { key: "pnl", label: "Q1 Net P&L", align: "right", numFmt: PNL_FMT, colorCode: true },
  { key: "roi", label: "Q1 ROI %", align: "right", numFmt: "0.00\"%\"", colorCode: true },
];

const MONTH_LABEL = { apr:"April", may:"May", jun:"June", q1:"Q1", jul:"July", aug:"Aug", sep:"Sep", q2:"Q2",
  oct:"Oct", nov:"Nov", dec:"Dec", q3:"Q3",
  jan:"Jan", feb:"Feb", mar:"Mar", q4:"Q4", year:"FY" };

// ASCII-only PDF formatters — jsPDF's standard fonts are Latin-1, so the ₹ glyph
// (and any non-Latin char) corrupts the cell. Use "Rs" instead.
const pdfNum = (v) => {
  const a = Math.abs(v);
  if (a >= 1e7) return (v / 1e7).toFixed(2) + " Cr";
  if (a >= 1e5) return (v / 1e5).toFixed(2) + " L";
  if (a >= 1e3) return (v / 1e3).toFixed(1) + " K";
  return String(Math.round(v));
};
const pnlStr = (v) => (v >= 0 ? "+Rs " : "-Rs ") + pdfNum(Math.abs(v));
const roiStr = (v) => (v * 100).toFixed(2) + "%";
const fundStr = (cr) => "Rs " + (cr >= 1 ? cr.toFixed(2) + " Cr" : (cr * 100).toFixed(0) + " L");
// Shared PDF palette, so every report page reads as the same document.
const PDF_DARK = [13, 21, 38], PDF_CYAN = [0, 229, 255];
const PDF_GREEN = [22, 163, 74], PDF_RED = [225, 29, 72], PDF_MUTED = [120, 133, 152];

// Selectable periods on the User tab, in report order. Every period reads
// `r[key]` for P&L and `r[key + "_roi"]` for ROI, so one list drives the table,
// the Excel exports and the PDF section alike.
const PERIODS = [
  { key: "apr",  label: "Apr",  full: "April",         kind: "month",   q: "q1" },
  { key: "may",  label: "May",  full: "May",           kind: "month",   q: "q1" },
  { key: "jun",  label: "Jun",  full: "June",          kind: "month",   q: "q1" },
  { key: "q1",   label: "Q1",   full: "Q1 total",      kind: "quarter", q: "q1" },
  { key: "jul",  label: "Jul",  full: "July",          kind: "month",   q: "q2" },
  { key: "aug",  label: "Aug",  full: "August",        kind: "month",   q: "q2" },
  { key: "sep",  label: "Sep",  full: "September",     kind: "month",   q: "q2" },
  { key: "q2",   label: "Q2",   full: "Q2 total",      kind: "quarter", q: "q2" },
  { key: "oct",  label: "Oct",  full: "October",       kind: "month",   q: "q3" },
  { key: "nov",  label: "Nov",  full: "November",      kind: "month",   q: "q3" },
  { key: "dec",  label: "Dec",  full: "December",      kind: "month",   q: "q3" },
  { key: "q3",   label: "Q3",   full: "Q3 total",      kind: "quarter", q: "q3" },
  { key: "jan",  label: "Jan",  full: "January",       kind: "month",   q: "q4" },
  { key: "feb",  label: "Feb",  full: "February",      kind: "month",   q: "q4" },
  { key: "mar",  label: "Mar",  full: "March",         kind: "month",   q: "q4" },
  { key: "q4",   label: "Q4",   full: "Q4 total",      kind: "quarter", q: "q4" },
  { key: "year", label: "FY",   full: "FY total (YTD)", kind: "total" },
];
const ALL_PERIODS = Object.fromEntries(PERIODS.map(p => [p.key, true]));
// `id` matches PERIODS[].q for the quarters ("year" for the FY roll-up), so a
// period can be mapped back to its group with `p.q || p.key`.
const PERIOD_GROUPS = [
  { id: "q1",   short: "Q1", span: "Apr–Jun", title: "Q1 · Apr–Jun", keys: ["apr", "may", "jun", "q1"] },
  { id: "q2",   short: "Q2", span: "Jul–Sep", title: "Q2 · Jul–Sep", keys: ["jul", "aug", "sep", "q2"] },
  { id: "q3",   short: "Q3", span: "Oct–Dec", title: "Q3 · Oct–Dec", keys: ["oct", "nov", "dec", "q3"] },
  { id: "q4",   short: "Q4", span: "Jan–Mar", title: "Q4 · Jan–Mar", keys: ["jan", "feb", "mar", "q4"] },
  { id: "year", short: "FY", span: "YTD",     title: "Full year",    keys: ["year"] },
];
const GROUP_BY_PERIOD = (p) => PERIOD_GROUPS.find(g => g.id === (p.q || p.key));

function Dashboard() {
const [theme, setTheme] = useState(() => localStorage.getItem("qd-theme") || "dark");

useEffect(() => {
  document.documentElement.setAttribute("data-theme", theme);
  localStorage.setItem("qd-theme", theme);
}, [theme]);

const MUTED_C  = theme === 'dark' ? '#6b8cbb' : '#56688a';
const AXIS_C   = theme === 'dark' ? '#b0c4de' : '#3a4a63';
const MUTED2_C = theme === 'dark' ? '#4a6490' : '#8493ad';
const TIP_BG   = theme === 'dark' ? '#111d33' : '#ffffff';
const TIP_BORDER = theme === 'dark' ? '#1e2d4a' : '#d5deec';

const [view, setView] = useState("monthly"); // monthly | quarterly | user | strategy
const [selectedMonth, setSelectedMonth] = useState("q1");
const [sortBy, setSortBy] = useState("roi");
const [userSearch, setUserSearch] = useState(""); // User tab: filters the table and scopes its export
const [periodSel, setPeriodSel] = useState(ALL_PERIODS); // User tab: which months/quarters to show
const [showPeriods, setShowPeriods] = useState(false);   // period picker popover

// Close the period popover on Esc or a click outside it — same contract as the
// KPI quarter drill-downs above.
useEffect(() => {
  if (!showPeriods) return;
  const onKey = (e) => { if (e.key === "Escape") setShowPeriods(false); };
  const onDown = (e) => {
    if (e.target && e.target.closest && !e.target.closest("[data-period-filter]")) setShowPeriods(false);
  };
  window.addEventListener("keydown", onKey);
  document.addEventListener("mousedown", onDown);
  return () => { window.removeEventListener("keydown", onKey); document.removeEventListener("mousedown", onDown); };
}, [showPeriods]);

const [showExportModal, setShowExportModal] = useState(false);
const [exportScope, setExportScope] = useState("all"); // 'all' | 'fo' | 'cash'

// Quarter drill-down dropdown: 'q1' | 'q2' | 'fy' | null. Clicking the open
// card toggles it shut; Esc or a click anywhere off the KPI cards also closes.
// The Cash tab keeps its own copy so the two rows never fight over one value.
const [openQuarter, setOpenQuarter] = useState(null);
const [openCashQuarter, setOpenCashQuarter] = useState(null);
const toggleQuarter = (id) => setOpenQuarter(cur => (cur === id ? null : id));
const toggleCashQuarter = (id) => setOpenCashQuarter(cur => (cur === id ? null : id));
useEffect(() => {
  if (!openQuarter && !openCashQuarter) return;
  const closeAll = () => { setOpenQuarter(null); setOpenCashQuarter(null); };
  const onKey = (e) => { if (e.key === "Escape") closeAll(); };
  const onDown = (e) => {
    if (e.target && e.target.closest && !e.target.closest("[data-kpi-card]")) closeAll();
  };
  window.addEventListener("keydown", onKey);
  document.addEventListener("mousedown", onDown);
  return () => { window.removeEventListener("keydown", onKey); document.removeEventListener("mousedown", onDown); };
}, [openQuarter, openCashQuarter]);

// ── Report / Print state ──
const [showPrintModal, setShowPrintModal] = useState(false);
const [printMode, setPrintMode] = useState(false);   // browser print path
const [reportMode, setReportMode] = useState(false); // off-screen render for PDF capture
const [reportBusy, setReportBusy] = useState(false);
const themeBeforeReport = useRef(null);
const [printSel, setPrintSel] = useState({
  summary: true, monthly: true, quarterly: true, user: true, strategy: true, cash: false,
});
// Browser-print path: render selected sections, fire print dialog, reset.
useEffect(() => {
  if (!printMode) return;
  const t = setTimeout(() => { window.print(); setPrintMode(false); }, 350);
  const after = () => setPrintMode(false);
  window.addEventListener("afterprint", after);
  return () => { clearTimeout(t); window.removeEventListener("afterprint", after); };
}, [printMode]);
// PDF-report path: once sections are rendered, capture charts + build the PDF.
useEffect(() => {
  if (!reportMode) return;
  let cancelled = false;
  const t = setTimeout(async () => {
    try { await buildPdfReport(); }
    catch (e) { console.error("Report failed", e); alert("Report generation failed: " + e.message); }
    finally {
      if (!cancelled) {
        setReportMode(false); setReportBusy(false);
        if (themeBeforeReport.current) setTheme(themeBeforeReport.current); // restore theme
      }
    }
  }, 650); // give Recharts + the light-theme switch time to lay out
  return () => { cancelled = true; clearTimeout(t); };
}, [reportMode]);
const startPrint = () => { setShowPrintModal(false); setPrintMode(true); };
const startReport = () => {
  themeBeforeReport.current = theme;
  setTheme("light");           // captured charts read cleanly on a light page
  setShowPrintModal(false); setReportBusy(true); setReportMode(true);
};
// A section renders when its tab is active, OR during print/report capture when ticked.
const showSection = (id) => (printMode || reportMode) ? printSel[id] : view === id;
const [selectedCols, setSelectedCols] = useState({
  code: true,
  name: true,
  strategy: true,
  fund: true,
  apr: true,
  apr_roi: true,
  may: true,
  may_roi: true,
  jun: true,
  jun_roi: true,
  q1: true,
  q1_roi: true,
  jul: true,
  jul_roi: true,
  aug: true,
  aug_roi: true,
  sep: true,
  sep_roi: true,
  q2: true,
  q2_roi: true,
  oct: true,
  oct_roi: true,
  nov: true,
  nov_roi: true,
  dec: true,
  dec_roi: true,
  q3: true,
  q3_roi: true,
  jan: true,
  jan_roi: true,
  feb: true,
  feb_roi: true,
  mar: true,
  mar_roi: true,
  q4: true,
  q4_roi: true,
  year: true,
  year_roi: true,
  ann_pnl: true,
  ann_roi: true,
});

// Generic styled-xlsx exporter — reused by the global modal AND every per-tab button.
const exportRowsToExcel = async (rows, columns, sheetLabel, fileName) => {
  try {
    if (!ExcelJS) { alert("ExcelJS library not loaded. Please check your internet connection."); return; }
    if (!columns || columns.length === 0) { alert("No columns selected to export."); return; }
    if (!rows || rows.length === 0) { alert("No data to export on this sheet."); return; }

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet(String(sheetLabel).slice(0, 31));

    worksheet.columns = columns.map(col => ({
      header: col.label, key: col.key, width: 15,
      style: { font: { name: 'Segoe UI', size: 10 }, alignment: { vertical: 'middle', horizontal: col.align || 'left' } }
    }));

    const headerRow = worksheet.getRow(1);
    headerRow.height = 28;
    const isDark = theme === "dark";
    const headerBg = isDark ? "FF0D1526" : "FFF3F6FB";
    const headerFg = isDark ? "FF00E5FF" : "FF0091B3";
    const headerBorderColor = isDark ? "FF1E2D4A" : "FFD5DEEC";
    columns.forEach((colDef, idx) => {
      const cell = headerRow.getCell(idx + 1);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: headerBg } };
      cell.font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: headerFg } };
      cell.border = { bottom: { style: 'medium', color: { argb: headerBorderColor } } };
      cell.alignment = { vertical: 'middle', horizontal: colDef.align || 'left' };
    });

    rows.forEach((row) => {
      const rowData = {};
      columns.forEach(col => { rowData[col.key] = row[col.key] ?? null; });
      const addedRow = worksheet.addRow(rowData);
      addedRow.height = 20;
      columns.forEach((colDef, idx) => {
        const cell = addedRow.getCell(idx + 1);
        const val = row[colDef.key];
        cell.border = {
          top: { style: 'thin', color: { argb: 'FFE0E0E0' } },
          left: { style: 'thin', color: { argb: 'FFE0E0E0' } },
          bottom: { style: 'thin', color: { argb: 'FFE0E0E0' } },
          right: { style: 'thin', color: { argb: 'FFE0E0E0' } }
        };
        if (colDef.numFmt) cell.numFmt = colDef.numFmt;
        if (colDef.colorCode && typeof val === 'number') {
          if (val > 0) {
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE6F4EA' } };
            cell.font = { name: 'Segoe UI', size: 10, color: { argb: 'FF137333' }, bold: true };
          } else if (val < 0) {
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFCE8E6' } };
            cell.font = { name: 'Segoe UI', size: 10, color: { argb: 'FFC5221F' }, bold: true };
          }
        }
      });
    });

    columns.forEach((colDef, idx) => {
      const column = worksheet.getColumn(idx + 1);
      let maxLen = Math.max(12, String(colDef.label).length + 2);
      column.eachCell({ includeEmpty: true }, cell => {
        const valStr = (cell.value === null || cell.value === undefined) ? ''
          : (typeof cell.value === 'object' && cell.value.text ? cell.value.text.toString() : cell.value.toString());
        if (valStr.length + 6 > maxLen) maxLen = valStr.length + 6;
      });
      column.width = Math.min(maxLen, 30);
    });

    // Freeze header row for easier scrolling
    worksheet.views = [{ state: 'frozen', ySplit: 1 }];

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    saveAs(blob, fileName);
  } catch (error) {
    console.error("Export failed", error);
    alert("An error occurred during export: " + error.message);
  }
};

// Global modal export (scope + column picker)
const handleExportExcel = async () => {
  const exportData = exportScope === "all" ? DATA_ALL : exportScope === "cash" ? DATA_CASH : DATA;
  const activeCols = EXPORT_COLUMNS.filter(c => selectedCols[c.key]);
  await exportRowsToExcel(exportData, activeCols, "Quant FY2026-27", `Quant_FY2026-27_${exportScope.toUpperCase()}.xlsx`);
  setShowExportModal(false);
};

// ── SINGLE-ACCOUNT REPORT ───────────────────────────────────────────────────
// One wide row of 23 columns reads like a database dump, not a report. When the
// User tab is narrowed to exactly one account, export a portrait statement
// instead: identity band, key figures with peer context, then a month-by-month
// table carrying a running FY total and an inline magnitude bar.
const exportAccountReport = async (r, sel) => {
  try {
    if (!ExcelJS) { alert("ExcelJS library not loaded. Please check your internet connection."); return; }

    const NAVY = "FF0D1526", CYAN = "FF00E5FF", ACC = "FF0091B3", SUB = "FFB9C6D9";
    const INK = "FF1F2A3D", MUTED = "FF6B7A90", LINE = "FFD5DEEC", BAND = "FFF3F6FB";
    const POS_BG = "FFE6F4EA", POS_FG = "FF137333";
    const NEG_BG = "FFFCE8E6", NEG_FG = "FFC5221F";
    const F = "Segoe UI";

    const wb = new ExcelJS.Workbook();
    wb.creator = "Quant Strategy Dashboard";
    const safeName = (r.name || "Account").replace(/[\\\/\?\*\[\]:]/g, "-").slice(0, 28);
    const ws = wb.addWorksheet(safeName || "Account", {
      views: [{ showGridLines: false }],
      pageSetup: {
        paperSize: 9, orientation: "portrait", fitToPage: true, fitToWidth: 1, fitToHeight: 0,
        margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 },
      },
    });
    ws.columns = [{ width: 2 }, { width: 30 }, { width: 18 }, { width: 12 }, { width: 18 }, { width: 26 }, { width: 2 }];

    const cell = (row, col, value, o = {}) => {
      const c = ws.getRow(row).getCell(col);
      if (value !== undefined) c.value = value;
      if (o.numFmt) c.numFmt = o.numFmt;
      c.font = { name: F, size: o.size || 10, bold: !!o.bold, italic: !!o.italic, color: { argb: o.fg || INK } };
      if (o.bg) c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: o.bg } };
      c.alignment = { vertical: "middle", horizontal: o.align || "left", indent: o.indent || 0, wrapText: !!o.wrap };
      if (o.border) c.border = o.border;
      return c;
    };
    // Style every cell in the range first, THEN merge — ExcelJS only paints a
    // merged block solidly if the slave cells carry the fill too.
    const band = (row, c1, c2, value, o = {}) => {
      for (let c = c1; c <= c2; c++) cell(row, c, c === c1 ? value : null, o);
      ws.mergeCells(row, c1, row, c2);
      return ws.getRow(row).getCell(c1);
    };
    const under = { bottom: { style: "thin", color: { argb: LINE } } };
    const topline = { top: { style: "thin", color: { argb: LINE } } };
    const pnlTone = (v) => (v > 0 ? { fg: POS_FG, bg: POS_BG } : v < 0 ? { fg: NEG_FG, bg: NEG_BG, bold: true } : { fg: MUTED });
    const pctTxt = (v) => (v >= 0 ? "+" : "") + (v * 100).toFixed(2) + "%";
    const today = new Date().toLocaleDateString("en-IN", { day: "2-digit", month: "short", year: "numeric" });

    // ── peer context: a number means more next to the field it competes in ──
    const q1Rank = ranked.findIndex(x => x.code === r.code) + 1;
    const fySorted = [...DATA].filter(x => x.year !== 0).sort((a, b) => b.year_roi - a.year_roi);
    const fyRank = fySorted.findIndex(x => x.code === r.code) + 1;
    const avg = (arr, k) => (arr.length ? arr.reduce((s, x) => s + x[k], 0) / arr.length : 0);
    const peerQ1 = avg(ranked, "q1_roi"), peerFY = avg(fySorted, "year_roi");

    // ── period selection ──
    const on = (k) => !sel || sel[k] !== false;
    const allOn = PERIODS.every(p => on(p.key));
    const scope = PERIODS.filter(p => on(p.key)).map(p => p.full).join("  ·  ");

    // ── month series ──
    const months = FY_MONTHS.filter(m => on(m.key)).map(m => ({
      label: m.label + " 2026", key: m.key, q: m.q,
      pnl: r[m.key] || 0, roi: r[m.key + "_roi"] || 0,
    }));
    const traded = months.filter(m => m.pnl !== 0 || m.roi !== 0);
    const wins = traded.filter(m => m.pnl > 0).length;
    const maxAbs = Math.max(1, ...traded.map(m => Math.abs(m.pnl)));
    const best = traded.slice().sort((a, b) => b.pnl - a.pnl)[0];
    const worst = traded.slice().sort((a, b) => a.pnl - b.pnl)[0];
    // Counted off the account itself — a period filter must not change the fact.
    const q2Traded = FY_MONTHS.filter(m => m.q === "q2" && ((r[m.key] || 0) !== 0 || (r[m.key + "_roi"] || 0) !== 0)).length;
    const q3Traded = FY_MONTHS.filter(m => m.q === "q3" && ((r[m.key] || 0) !== 0 || (r[m.key + "_roi"] || 0) !== 0)).length;
    const q4Traded = FY_MONTHS.filter(m => m.q === "q4" && ((r[m.key] || 0) !== 0 || (r[m.key + "_roi"] || 0) !== 0)).length;

    let R = 1;
    ws.getRow(R).height = 6; R++;

    // ── IDENTITY BAND ──
    band(R, 2, 6, (r.name || "").toUpperCase(), { size: 18, bold: true, fg: CYAN, bg: NAVY, indent: 1 });
    ws.getRow(R).height = 34; R++;
    band(R, 2, 6, "ACCOUNT PERFORMANCE REPORT   ·   QUANT STRATEGY FY 2026-27", { size: 9, fg: SUB, bg: NAVY, indent: 1 });
    ws.getRow(R).height = 18; R++;
    band(R, 2, 6, `Code ${r.code}    ·    ${r.strategy || "No strategy tag"}    ·    ${r.segment || "—"}    ·    Capital ₹${r.fund.toFixed(2)} Cr    ·    Generated ${today}`,
      { size: 9, fg: MUTED, bg: BAND, indent: 1 });
    ws.getRow(R).height = 20; R++;
    if (!allOn) {
      band(R, 2, 6, `Filtered report — showing ${scope} only`, { size: 9, bold: true, fg: ACC, bg: "FFE3ECF7", indent: 1 });
      ws.getRow(R).height = 18; R++;
    }
    R++;

    // ── KEY FIGURES ──
    band(R, 2, 6, "KEY FIGURES", { size: 10, bold: true, fg: ACC, border: { bottom: { style: "medium", color: { argb: ACC } } } });
    ws.getRow(R).height = 22; R++;

    const figure = (label, value, o, note) => {
      cell(R, 2, label, { size: 10, fg: INK, border: under });
      for (let c = 3; c <= 4; c++) cell(R, c, c === 3 ? value : null, { size: 11, bold: true, align: "right", border: under, ...o });
      ws.mergeCells(R, 3, R, 4);
      for (let c = 5; c <= 6; c++) cell(R, c, c === 5 ? (note || null) : null, { size: 9, fg: MUTED, italic: true, border: under, indent: 1 });
      ws.mergeCells(R, 5, R, 6);
      ws.getRow(R).height = 19; R++;
    };
    if (on("q1")) {
      figure("Q1 Net P&L  (Apr–Jun)", r.q1, { numFmt: PNL_FMT, ...pnlTone(r.q1) },
        q1Rank ? `Rank ${q1Rank} of ${ranked.length} F&O accounts trading in Q1` : "");
      figure("Q1 ROI", r.q1_roi, { numFmt: ROI_FMT, ...pnlTone(r.q1_roi) },
        `Peer average ${pctTxt(peerQ1)}  ·  ${r.q1_roi >= peerQ1 ? "above" : "below"} average`);
    }
    if (on("q2")) {
      figure("Q2 Net P&L  (Jul–Sep, YTD)", r.q2, { numFmt: PNL_FMT, ...pnlTone(r.q2) },
        `${q2Traded} of 3 months traded so far`);
      figure("Q2 ROI  (YTD)", r.q2_roi, { numFmt: ROI_FMT, ...pnlTone(r.q2_roi) }, "");
    }
    if (on("q3")) {
      figure("Q3 Net P&L  (Oct–Dec, YTD)", r.q3, { numFmt: PNL_FMT, ...pnlTone(r.q3) },
        `${q3Traded} of 3 months traded so far`);
      figure("Q3 ROI  (YTD)", r.q3_roi, { numFmt: ROI_FMT, ...pnlTone(r.q3_roi) }, "");
    }
    if (on("q4")) {
      figure("Q4 Net P&L  (Jan–Mar, YTD)", r.q4, { numFmt: PNL_FMT, ...pnlTone(r.q4) },
        `${q4Traded} of 3 months traded so far`);
      figure("Q4 ROI  (YTD)", r.q4_roi, { numFmt: ROI_FMT, ...pnlTone(r.q4_roi) }, "");
    }
    if (on("year")) {
      figure("FY Net P&L  (YTD)", r.year, { numFmt: PNL_FMT, bold: true, ...pnlTone(r.year) },
        fyRank ? `Rank ${fyRank} of ${fySorted.length} F&O accounts trading this FY` : "");
      figure("FY ROI  (YTD)", r.year_roi, { numFmt: ROI_FMT, bold: true, ...pnlTone(r.year_roi) },
        `Peer average ${pctTxt(peerFY)}  ·  ${r.year_roi >= peerFY ? "above" : "below"} average`);
      figure("Annualised ROI", r.ann_roi, { numFmt: ROI_FMT, ...pnlTone(r.ann_roi) },
        "Q1 run-rate × 4 — a projection, not a commitment");
    }
    figure("Capital Deployed", r.fund, { numFmt: FUND_FMT, fg: INK }, "As recorded in the strategy workbook");
    if (best) figure("Best Month", best.pnl, { numFmt: PNL_FMT, ...pnlTone(best.pnl) }, `${best.label}  ·  ${pctTxt(best.roi)}`);
    if (worst && traded.length > 1) figure("Weakest Month", worst.pnl, { numFmt: PNL_FMT, ...pnlTone(worst.pnl) }, `${worst.label}  ·  ${pctTxt(worst.roi)}`);
    if (traded.length) figure("Profitable Months", `${wins} of ${traded.length}`, { fg: INK, align: "right" }, "Months closing with a positive net result");
    R++;

    // ── MONTH-BY-MONTH ──
    const allMonthsOn = FY_MONTHS.every(m => on(m.key));
    band(R, 2, 6, allMonthsOn ? "MONTH-BY-MONTH BREAKDOWN" : "SELECTED PERIODS", { size: 10, bold: true, fg: ACC, border: { bottom: { style: "medium", color: { argb: ACC } } } });
    ws.getRow(R).height = 22; R++;

    ["Period", "Net P&L", "ROI", allMonthsOn ? "Cumulative FY" : "Cumulative", months.length ? "Relative Size" : ""].forEach((h, i) => {
      const left = i === 0 || i === 4;
      cell(R, i + 2, h, { size: 9, bold: true, fg: CYAN, bg: NAVY, align: left ? "left" : "right", indent: left ? 1 : 0 });
    });
    ws.getRow(R).height = 22; R++;

    let cum = 0;
    const totalRow = (label, pnl, roi, tone) => {
      cell(R, 2, label, { size: 10, bold: true, fg: INK, bg: tone, border: topline, indent: 1 });
      cell(R, 3, pnl, { size: 10, bold: true, numFmt: PNL_FMT, align: "right", border: topline, ...pnlTone(pnl) });
      cell(R, 4, roi, { size: 10, bold: true, numFmt: ROI_FMT, align: "right", border: topline, ...pnlTone(roi) });
      // Cumulative only means something once month rows have been written.
      cell(R, 5, months.length ? cum : "—", { size: 10, bold: true, numFmt: months.length ? PNL_FMT : null,
        align: "right", bg: tone, border: topline, fg: !months.length ? MUTED : cum >= 0 ? POS_FG : NEG_FG });
      cell(R, 6, null, { bg: tone, border: topline });
      ws.getRow(R).height = 20; R++;
    };

    months.forEach((m, i) => {
      const isTraded = m.pnl !== 0 || m.roi !== 0;
      cum += m.pnl;
      const zebra = i % 2 === 1 ? BAND : undefined;
      cell(R, 2, m.label, { size: 10, fg: isTraded ? INK : MUTED, italic: !isTraded, bg: zebra, border: under, indent: 1 });
      if (isTraded) {
        cell(R, 3, m.pnl, { size: 10, numFmt: PNL_FMT, align: "right", border: under, ...pnlTone(m.pnl) });
        cell(R, 4, m.roi, { size: 10, numFmt: ROI_FMT, align: "right", border: under, ...pnlTone(m.roi) });
        cell(R, 5, cum, { size: 10, numFmt: PNL_FMT, align: "right", bg: zebra, border: under, bold: cum < 0, fg: cum >= 0 ? POS_FG : NEG_FG });
        // Inline magnitude bar scaled against this account's largest month, so
        // the shape of the year reads without opening a chart.
        const width = Math.max(1, Math.round((Math.abs(m.pnl) / maxAbs) * 20));
        cell(R, 6, "█".repeat(width), { size: 10, align: "left", bg: zebra, fg: m.pnl >= 0 ? POS_FG : NEG_FG, indent: 1 });
      } else {
        cell(R, 3, "—", { size: 10, align: "right", fg: MUTED, bg: zebra, border: under });
        cell(R, 4, "—", { size: 10, align: "right", fg: MUTED, bg: zebra, border: under });
        cell(R, 5, "—", { size: 10, align: "right", fg: MUTED, bg: zebra, border: under });
        cell(R, 6, "not traded", { size: 9, italic: true, fg: MUTED, bg: zebra, indent: 1 });
      }
      ws.getRow(R).height = 19; R++;
      // Close a quarter once its last selected month has been written.
      const next = months[i + 1];
      if (m.q === "q1" && (!next || next.q !== "q1") && on("q1")) totalRow("Q1 Total  (Apr–Jun)", r.q1, r.q1_roi, "FFEFF4FA");
      if (m.q === "q2" && (!next || next.q !== "q2") && on("q2")) totalRow("Q2 Total  (Jul–Sep)", r.q2, r.q2_roi, "FFEFF4FA");
      if (m.q === "q3" && (!next || next.q !== "q3") && on("q3")) totalRow("Q3 Total  (Oct–Dec)", r.q3, r.q3_roi, "FFEFF4FA");
      if (m.q === "q4" && (!next || next.q !== "q4") && on("q4")) totalRow("Q4 Total  (Jan–Mar)", r.q4, r.q4_roi, "FFEFF4FA");
    });
    // Quarter totals still belong in the sheet when no month rows were selected.
    if (!months.length) {
      if (on("q1")) totalRow("Q1 Total  (Apr–Jun)", r.q1, r.q1_roi, "FFEFF4FA");
      if (on("q2")) totalRow("Q2 Total  (Jul–Sep)", r.q2, r.q2_roi, "FFEFF4FA");
      if (on("q3")) totalRow("Q3 Total  (Oct–Dec)", r.q3, r.q3_roi, "FFEFF4FA");
      if (on("q4")) totalRow("Q4 Total  (Jan–Mar)", r.q4, r.q4_roi, "FFEFF4FA");
    }
    if (on("year")) totalRow("FY TOTAL  (YTD)", r.year, r.year_roi, "FFE3ECF7");
    R++;

    band(R, 2, 6, (allMonthsOn ? "" : "Cumulative runs over the periods shown, not the full year.  ·  ") +
      "Generated from the Quant Strategy dashboard  ·  Figures are net, as recorded in the source workbook  ·  FY 2026-27 Apr-Mar",
      { size: 8, italic: true, fg: MUTED, indent: 1 });

    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const slug = (r.name || r.code).replace(/[^A-Za-z0-9]+/g, "-").replace(/^-+|-+$/g, "");
    const span = allOn ? "" : "_" + PERIODS.filter(p => on(p.key)).map(p => p.label).join("-");
    saveAs(blob, `Quant_${slug}_${r.code}${span}_FY2026-27.xlsx`);
  } catch (error) {
    console.error("Account report export failed", error);
    alert("An error occurred during export: " + error.message);
  }
};

// ── Per-tab (per-sheet) exports ──
const exportUserSheet = () => {
  const rows = userFiltered;
  if (!rows.length) { alert("No accounts match \"" + userSearch.trim() + "\" — nothing to export."); return; }
  if (!activePeriods.length) { alert("Pick at least one month or quarter in the Periods filter."); return; }
  // A single match gets the portrait statement; several still get the grid.
  if (rows.length === 1) return exportAccountReport(rows[0], periodSel);
  const label = userSearch.trim();
  const slug = label ? "_" + label.replace(/[^A-Za-z0-9]+/g, "-").replace(/^-+|-+$/g, "") : "";
  const span = allPeriodsOn ? "" : "_" + activePeriods.map(p => p.label).join("-");
  return exportRowsToExcel(rows, userExportCols, "User Performance",
    `Quant_UserPerformance${slug}${span}_FY2026-27.xlsx`);
};
const exportCashSheet = () =>
  exportRowsToExcel(cashRanked, COLS_ACCOUNT_FULL, "Cash ETF ATS", "Quant_Cash-ETF-ATS_FY2026-27.xlsx");
const exportStrategySheet = () =>
  exportRowsToExcel(strategyData, COLS_STRATEGY, "Strategy Analysis", "Quant_StrategyAnalysis_FY2026-27.xlsx");
const exportQuarterSheet = () =>
  exportRowsToExcel(ranked, COLS_ACCOUNT_FULL, "Quarter Summary", "Quant_QuarterSummary_FY2026-27.xlsx");
const exportMonthlySheet = () => {
  const key = selectedMonth, roiKey = key + "_roi";
  const rows = [...DATA].filter(r => Math.abs(r[key]) > 0)
    .sort((a, b) => (sortBy === "roi" ? b[roiKey] - a[roiKey] : b[key] - a[key]));
  const lbl = MONTH_LABEL[key] || key;
  const cols = [
    { key: "code", label: "Code", align: "left" },
    { key: "name", label: "Name", align: "left" },
    { key: "strategy", label: "Strategy", align: "left" },
    { key: "fund", label: "Fund (Cr)", align: "right", numFmt: FUND_FMT },
    { key, label: `${lbl} P&L`, align: "right", numFmt: PNL_FMT, colorCode: true },
    { key: roiKey, label: `${lbl} ROI`, align: "right", numFmt: ROI_FMT, colorCode: true },
  ];
  exportRowsToExcel(rows, cols, `Monthly ${lbl}`, `Quant_Monthly_${lbl}_FY2026-27.xlsx`);
};

// ── USER TAB PDF ────────────────────────────────────────────────────────────
// The Excel export is for working with the numbers; this is the version you
// hand to someone. It carries the same cover band as the full dashboard report,
// then either a statement page for a single account or the comparison table.
const exportUserPdf = () => {
  const JsPDF = jsPDF;
  if (!JsPDF) { alert("PDF library not loaded."); return; }
  const rows = userFiltered;
  if (!rows.length) { alert("No accounts match \"" + userSearch.trim() + "\" — nothing to export."); return; }
  if (!activePeriods.length) { alert("Pick at least one month or quarter in the Periods filter."); return; }

  try {
    const doc = new JsPDF({ orientation: "portrait", unit: "pt", format: "a4" });
    const W = doc.internal.pageSize.getWidth();
    const M = 40, CONTENT_W = W - M * 2;
    const gr = (v) => (v >= 0 ? PDF_GREEN : PDF_RED);
    let y = 120;

    const sectionTitle = (title) => {
      doc.setDrawColor(0, 150, 179); doc.setLineWidth(3);
      doc.line(M, y, M + 24, y);
      doc.setFont("helvetica", "bold"); doc.setFontSize(13); doc.setTextColor(20, 30, 50);
      doc.text(title.toUpperCase(), M + 32, y + 4);
      y += 20;
    };
    const note = (text, italic) => {
      doc.setFont("helvetica", italic ? "italic" : "normal"); doc.setFontSize(9);
      doc.setTextColor(PDF_MUTED[0], PDF_MUTED[1], PDF_MUTED[2]);
      doc.text(text, M, y + 8); y += 18;
    };
    const table = (head, body, colStyles) => {
      autoTable(doc, {
        startY: y, margin: { left: M, right: M }, theme: "striped",
        head: [head], body,
        styles: { fontSize: 8, cellPadding: 3, overflow: "linebreak" },
        headStyles: { fillColor: PDF_DARK, textColor: PDF_CYAN, fontSize: 8 },
        alternateRowStyles: { fillColor: [244, 246, 251] },
        columnStyles: colStyles || {},
        didParseCell: (d) => {
          if (d.section === "body" && typeof d.cell.raw === "string") {
            const t = d.cell.raw;
            if (/^[+-]/.test(t)) d.cell.styles.textColor = t[0] === "-" ? PDF_RED : PDF_GREEN;
            if (t[0] === "-" || /Total/i.test(String(d.row.raw[0]))) d.cell.styles.fontStyle = "bold";
          }
        },
      });
      y = doc.lastAutoTable.finalY + 22;
    };

    // Cover band — identical to the full dashboard report.
    doc.setFillColor(PDF_DARK[0], PDF_DARK[1], PDF_DARK[2]); doc.rect(0, 0, W, 96, "F");
    doc.setTextColor(0, 229, 255); doc.setFont("helvetica", "bold"); doc.setFontSize(20);
    doc.text("Quant Strategy Dashboard", M, 42);
    doc.setFont("helvetica", "normal"); doc.setFontSize(11); doc.setTextColor(210, 220, 235);
    doc.text("FY 2026-27   |   Full-Year Performance Report   |   April 2026 - March 2027", M, 64);
    doc.setFontSize(9); doc.setTextColor(150, 165, 185);
    doc.text("Generated " + new Date().toLocaleString("en-IN"), M, 82);

    const on = (k) => periodSel[k] !== false;
    const q = userSearch.trim();
    const scope = activePeriods.map(p => p.full).join("  |  ");
    let fileName;

    if (rows.length === 1) {
      // ── single account: a statement page ──
      const r = rows[0];
      sectionTitle("Account Performance - " + r.name);
      note(`Code ${r.code}   |   ${r.strategy || "No strategy tag"}   |   ${r.segment || "-"}   |   Capital ${fundStr(r.fund)}`);
      if (!allPeriodsOn) note("Filtered report - showing " + scope + " only", true);
      y += 6;

      // Roll-up cards for whichever totals are selected.
      const cards = [];
      if (on("q1")) cards.push(["Q1 NET P&L  (APR-JUN)", r.q1, r.q1_roi]);
      if (on("q2")) cards.push(["Q2 NET P&L  (JUL-SEP, YTD)", r.q2, r.q2_roi]);
      if (on("year")) cards.push(["FY NET P&L  (YTD)", r.year, r.year_roi]);
      if (cards.length) {
        const gap = 12, cw = (CONTENT_W - gap * (cards.length - 1)) / cards.length, ch = 66;
        cards.forEach((c, i) => {
          const x = M + i * (cw + gap), col = gr(c[1]);
          doc.setFillColor(247, 249, 252); doc.setDrawColor(226, 232, 242); doc.setLineWidth(0.6);
          doc.roundedRect(x, y, cw, ch, 6, 6, "FD");
          doc.setFillColor(col[0], col[1], col[2]); doc.roundedRect(x, y + 6, 4, ch - 12, 2, 2, "F");
          doc.setFont("helvetica", "bold"); doc.setFontSize(7.5); doc.setTextColor(120, 133, 152);
          doc.text(c[0], x + 16, y + 20);
          doc.setFontSize(15); doc.setTextColor(col[0], col[1], col[2]);
          doc.text(pnlStr(c[1]), x + 16, y + 42);
          doc.setFont("helvetica", "normal"); doc.setFontSize(9); doc.setTextColor(90, 105, 125);
          doc.text("ROI " + roiStr(c[2]), x + 16, y + 57);
        });
        y += ch + 24;
      }

      // Key figures, with the peer context that makes a lone number mean something.
      const q1Rank = ranked.findIndex(x => x.code === r.code) + 1;
      const fySorted = [...DATA].filter(x => x.year !== 0).sort((a, b) => b.year_roi - a.year_roi);
      const fyRank = fySorted.findIndex(x => x.code === r.code) + 1;
      const avg = (arr, k) => (arr.length ? arr.reduce((s, x) => s + x[k], 0) / arr.length : 0);
      const monthsSel = FY_MONTHS.filter(m => on(m.key));
      const tradedSel = monthsSel.filter(m => (r[m.key] || 0) !== 0 || (r[m.key + "_roi"] || 0) !== 0);
      const wins = tradedSel.filter(m => (r[m.key] || 0) > 0).length;
      const rank = (n, total) => (n ? `Rank ${n} of ${total}` : "-");

      const figures = [];
      if (on("q1")) {
        figures.push(["Q1 ROI", roiStr(r.q1_roi), rank(q1Rank, ranked.length) + " by Q1 ROI  |  peer avg " + roiStr(avg(ranked, "q1_roi"))]);
      }
      if (on("year")) {
        figures.push(["FY ROI (YTD)", roiStr(r.year_roi), rank(fyRank, fySorted.length) + " by FY ROI  |  peer avg " + roiStr(avg(fySorted, "year_roi"))]);
        figures.push(["Annualised ROI", roiStr(r.ann_roi), "Q1 run-rate x 4 - a projection, not a commitment"]);
      }
      figures.push(["Capital Deployed", fundStr(r.fund), "As recorded in the strategy workbook"]);
      if (tradedSel.length) {
        const best = tradedSel.slice().sort((a, b) => (r[b.key] || 0) - (r[a.key] || 0))[0];
        const worst = tradedSel.slice().sort((a, b) => (r[a.key] || 0) - (r[b.key] || 0))[0];
        figures.push(["Best Month", pnlStr(r[best.key] || 0), best.label + " 2026  |  " + roiStr(r[best.key + "_roi"] || 0)]);
        if (tradedSel.length > 1) figures.push(["Weakest Month", pnlStr(r[worst.key] || 0), worst.label + " 2026  |  " + roiStr(r[worst.key + "_roi"] || 0)]);
        figures.push(["Profitable Months", wins + " of " + tradedSel.length, "Months closing with a positive net result"]);
      }
      sectionTitle("Key Figures");
      table(["Metric", "Value", "Context"], figures,
        { 0: { cellWidth: 130, fontStyle: "bold", textColor: [20, 30, 50] }, 1: { cellWidth: 80, halign: "right" } });

      if (monthsSel.length) {
        let cum = 0;
        const body = [];
        monthsSel.forEach((m, i) => {
          const pnl = r[m.key] || 0, roi = r[m.key + "_roi"] || 0;
          const isTraded = pnl !== 0 || roi !== 0;
          cum += pnl;
          body.push([m.label + " 2026", isTraded ? pnlStr(pnl) : "not traded",
            isTraded ? roiStr(roi) : "", isTraded ? pnlStr(cum) : ""]);
          const next = monthsSel[i + 1];
          if (m.q === "q1" && (!next || next.q !== "q1") && on("q1")) body.push(["Q1 Total (Apr-Jun)", pnlStr(r.q1), roiStr(r.q1_roi), pnlStr(cum)]);
          if (m.q === "q2" && (!next || next.q !== "q2") && on("q2")) body.push(["Q2 Total (Jul-Sep)", pnlStr(r.q2), roiStr(r.q2_roi), pnlStr(cum)]);
        });
        if (on("year")) body.push(["FY Total (YTD)", pnlStr(r.year), roiStr(r.year_roi), pnlStr(cum)]);
        const allMonthsOn = FY_MONTHS.every(m => on(m.key));
        sectionTitle(allMonthsOn ? "Month-by-Month Breakdown" : "Selected Periods");
        table(["Period", "Net P&L", "ROI", allMonthsOn ? "Cumulative FY" : "Cumulative"], body,
          { 0: { cellWidth: 130 }, 1: { halign: "right" }, 2: { halign: "right" }, 3: { halign: "right" } });
        if (!allMonthsOn) note("Cumulative runs over the periods shown, not the full year.", true);
      }
      const slug = (r.name || r.code).replace(/[^A-Za-z0-9]+/g, "-").replace(/^-+|-+$/g, "");
      const span = allPeriodsOn ? "" : "_" + activePeriods.map(p => p.label).join("-");
      fileName = `Quant_${slug}_${r.code}${span}_FY2026-27.pdf`;
    } else {
      // ── several accounts: the comparison table ──
      const wide = activePeriods.length > 4;
      const cols = wide ? activePeriods.filter(p => p.kind !== "month") : activePeriods;
      sectionTitle("User Performance (" + cols.map(p => p.label).join(" / ") + ")");
      if (q) note(`Filtered by "${q}"  -  ${rows.length} of ${ranked.length} accounts`);
      if (wide) note("Month detail omitted here for width - the Excel export carries every selected period.", true);
      table(["#", "Code", "Name", "Strategy", "Fund", ...cols.flatMap(p => [p.label + " P&L", p.label + " ROI"])],
        rows.map((r, i) => [String(userRank.get(r.code) || i + 1), r.code, r.name, r.strategy || "-", r.fund.toFixed(2),
          ...cols.flatMap(p => [pnlStr(r[p.key]), roiStr(r[p.key + "_roi"])])]),
        { 2: { cellWidth: 78 } });
      const slug = q ? "_" + q.replace(/[^A-Za-z0-9]+/g, "-").replace(/^-+|-+$/g, "") : "";
      const span = allPeriodsOn ? "" : "_" + activePeriods.map(p => p.label).join("-");
      fileName = `Quant_UserPerformance${slug}${span}_FY2026-27.pdf`;
    }

    doc.save(fileName);
  } catch (error) {
    console.error("User PDF export failed", error);
    alert("An error occurred building the PDF: " + error.message);
  }
};

// ── PDF REPORT BUILDER ──────────────────────────────────────────────────────
const buildPdfReport = async () => {
  const JsPDF = jsPDF;
  if (!JsPDF) { alert("PDF library not loaded — check your internet connection."); return; }

  const doc = new JsPDF({ orientation: "portrait", unit: "pt", format: "a4" });
  const W = doc.internal.pageSize.getWidth();
  const H = doc.internal.pageSize.getHeight();
  const M = 40, CONTENT_W = W - M * 2;
  const DARK = [13, 21, 38], CYAN = [0, 229, 255], GREEN = [22, 163, 74], RED = [225, 29, 72];
  let cursorY = 120;

  const ensureSpace = (needed) => { if (cursorY + needed > H - M) { doc.addPage(); cursorY = M; } };
  let firstSection = true;
  const sectionTitle = (title) => {
    if (!firstSection) { doc.addPage(); cursorY = M; }  // each section starts on a new page
    firstSection = false;
    ensureSpace(46);
    doc.setDrawColor(0, 150, 179); doc.setLineWidth(3);
    doc.line(M, cursorY, M + 24, cursorY);
    doc.setFont("helvetica", "bold"); doc.setFontSize(13); doc.setTextColor(20, 30, 50);
    doc.text(title.toUpperCase(), M + 32, cursorY + 4);
    cursorY += 20;
  };
  const addTable = (head, body, colStyles) => {
    autoTable(doc, {
      startY: cursorY, margin: { left: M, right: M }, theme: "striped",
      head: [head], body,
      styles: { fontSize: 8, cellPadding: 3, overflow: "linebreak" },
      headStyles: { fillColor: DARK, textColor: CYAN, fontSize: 8 },
      alternateRowStyles: { fillColor: [244, 246, 251] },
      columnStyles: colStyles || {},
      didParseCell: (data) => {
        if (data.section === "body" && typeof data.cell.raw === "string") {
          const t = data.cell.raw;
          if (/^[+-]/.test(t)) data.cell.styles.textColor = t[0] === "-" ? RED : GREEN;
          if (t[0] === "-") data.cell.styles.fontStyle = "bold";  // losses carry weight
        }
      },
    });
    cursorY = doc.lastAutoTable.finalY + 22;
  };
  const addChart = async (id) => {
    const el = document.getElementById(id);
    if (!el || !html2canvas) return;
    const canvas = await html2canvas(el, { backgroundColor: "#ffffff", scale: 2, logging: false });
    const imgW = CONTENT_W, imgH = canvas.height * imgW / canvas.width;
    ensureSpace(imgH + 8);
    doc.addImage(canvas.toDataURL("image/png"), "PNG", M, cursorY, imgW, imgH);
    cursorY += imgH + 14;
  };
  // Rounded KPI card with an accent bar, label, big value and sub-line.
  const kpiCard = (x, y, w, h, label, value, sub, accent, valColor) => {
    doc.setFillColor(247, 249, 252); doc.setDrawColor(226, 232, 242); doc.setLineWidth(0.6);
    doc.roundedRect(x, y, w, h, 6, 6, "FD");
    doc.setFillColor(accent[0], accent[1], accent[2]); doc.roundedRect(x, y + 6, 4, h - 12, 2, 2, "F");
    doc.setFont("helvetica", "bold"); doc.setFontSize(7.5); doc.setTextColor(120, 133, 152);
    doc.text(label.toUpperCase(), x + 16, y + 17);
    doc.setFont("helvetica", "bold"); doc.setFontSize(15); doc.setTextColor(valColor[0], valColor[1], valColor[2]);
    doc.text(value, x + 16, y + 37);
    if (sub) { doc.setFont("helvetica", "normal"); doc.setFontSize(7.5); doc.setTextColor(130, 142, 160); doc.text(sub, x + 16, y + 51); }
  };
  // Leaderboard row: rank badge + name/strategy on the left, ROI + P&L on the right.
  const leaderRow = (x, y, w, rank, name, strat, roi, pnl, positive, badge) => {
    const h = 30, col = positive ? GREEN : RED;
    doc.setFillColor(247, 249, 252); doc.setDrawColor(226, 232, 242); doc.setLineWidth(0.5);
    doc.roundedRect(x, y, w, h, 5, 5, "FD");
    doc.setFillColor(badge[0], badge[1], badge[2]); doc.circle(x + 16, y + h / 2, 9, "F");
    doc.setFont("helvetica", "bold"); doc.setFontSize(9); doc.setTextColor(255, 255, 255);
    doc.text(String(rank), x + 16, y + h / 2 + 3, { align: "center" });
    doc.setFontSize(9.5); doc.setTextColor(20, 30, 50);
    doc.text(doc.splitTextToSize(name, w - 130)[0], x + 30, y + 13);
    doc.setFont("helvetica", "normal"); doc.setFontSize(7.5); doc.setTextColor(120, 133, 152);
    doc.text((strat || "-").slice(0, 22), x + 30, y + 23);
    doc.setFont("helvetica", "bold"); doc.setFontSize(10); doc.setTextColor(col[0], col[1], col[2]);
    doc.text(roi, x + w - 12, y + 13, { align: "right" });
    doc.setFont("helvetica", "normal"); doc.setFontSize(8); doc.setTextColor(90, 105, 125);
    doc.text(pnl, x + w - 12, y + 24, { align: "right" });
  };

  try {
    // Cover band
    doc.setFillColor(DARK[0], DARK[1], DARK[2]); doc.rect(0, 0, W, 96, "F");
    doc.setTextColor(0, 229, 255); doc.setFont("helvetica", "bold"); doc.setFontSize(20);
    doc.text("Quant Strategy Dashboard", M, 42);
    doc.setFont("helvetica", "normal"); doc.setFontSize(11); doc.setTextColor(210, 220, 235);
    doc.text("FY 2026-27   |   Full-Year Performance Report   |   April 2026 - March 2027", M, 64);
    doc.setFontSize(9); doc.setTextColor(150, 165, 185);
    doc.text("Generated " + new Date().toLocaleString("en-IN"), M, 82);

    if (printSel.summary) {
      sectionTitle("Executive Summary");
      const NAVY = [20, 30, 50], VIOLET = [124, 92, 255];
      const gr = (v) => (v >= 0 ? GREEN : RED);

      // ── Hero banner: headline FY Net P&L ──
      const heroH = 62, hero = gr(totals.fyPnL);
      doc.setFillColor(totals.fyPnL >= 0 ? 236 : 253, totals.fyPnL >= 0 ? 248 : 236, totals.fyPnL >= 0 ? 240 : 236);
      doc.roundedRect(M, cursorY, CONTENT_W, heroH, 8, 8, "F");
      doc.setFillColor(hero[0], hero[1], hero[2]); doc.roundedRect(M, cursorY, 6, heroH, 3, 3, "F");
      doc.setFont("helvetica", "bold"); doc.setFontSize(8); doc.setTextColor(90, 105, 125);
      doc.text("FY NET P&L  (YTD, Q1 + Q2 + Q3 + Q4)", M + 22, cursorY + 22);
      doc.setFontSize(24); doc.setTextColor(hero[0], hero[1], hero[2]);
      doc.text(pnlStr(totals.fyPnL), M + 22, cursorY + 48);
      doc.setFont("helvetica", "normal"); doc.setFontSize(10); doc.setTextColor(70, 84, 104);
      doc.text("ROI " + roiStr(totals.fyROI), W - M - 22, cursorY + 26, { align: "right" });
      doc.setFontSize(9); doc.setTextColor(110, 124, 144);
      doc.text(totals.count + " accounts  |  " + totals.winners + " winners / " + totals.losers + " losers",
        W - M - 22, cursorY + 44, { align: "right" });
      cursorY += heroH + 16;

      // ── KPI cards (2 per row) ──
      const gapX = 16, gapY = 14, cardH = 62, cardW = (CONTENT_W - gapX) / 2;
      const cards = [
        ["Total AUM (Utilized)", fundStr(totals.totalFund), totals.count + " accounts", CYAN, NAVY],
        ["FY ROI (YTD)", roiStr(totals.fyROI), "Q1 + Q2 + Q3 + Q4 combined", CYAN, gr(totals.fyROI)],
        ["Q1 Net P&L (Apr-Jun)", pnlStr(totals.q1PnL), "ROI " + roiStr(totals.q1ROI), gr(totals.q1PnL), gr(totals.q1PnL)],
        ["Q2 Net P&L (Jul-Sep)", pnlStr(totals.q2PnL), "ROI " + roiStr(totals.q2ROI), gr(totals.q2PnL), gr(totals.q2PnL)],
        ["Q3 Net P&L (Oct-Dec)", pnlStr(totals.q3PnL), "ROI " + roiStr(totals.q3ROI), gr(totals.q3PnL), gr(totals.q3PnL)],
        ["Q4 Net P&L (Jan-Mar)", pnlStr(totals.q4PnL), "ROI " + roiStr(totals.q4ROI), gr(totals.q4PnL), gr(totals.q4PnL)],
      ];
      cards.forEach((c, i) => kpiCard(
        M + (i % 2) * (cardW + gapX), cursorY + Math.floor(i / 2) * (cardH + gapY),
        cardW, cardH, c[0], c[1], c[2], c[3], c[4]));
      cursorY += Math.ceil(cards.length / 2) * (cardH + gapY) + 8;

      // These headline figures are the whole book; the F&O tables that follow
      // leave Cash / ETF out, so the two will not tie out.
      doc.setFont("helvetica", "normal"); doc.setFontSize(8); doc.setTextColor(110, 124, 144);
      doc.text("Covers all " + totals.count + " accounts, including Cash / ETF / ATS ("
        + fundStr(cashScope.fund) + " AUM, FY " + pnlStr(cashScope.fy)
        + "). The F&O tables below exclude them.", M, cursorY);
      cursorY += 14;
    }

    if (printSel.monthly) {
      sectionTitle("Monthly Performance");
      await addChart("rpt-monthly-pnl");
      await addChart("rpt-monthly-roi");
      const fund = totals.totalFund, mroi = (p) => fund > 0 ? p / (fund * 1e7) : 0;
      const grM = (v) => (v >= 0 ? GREEN : RED);
      const cH = 56, rowGap = 12;
      ensureSpace(50 + rowGap + QUARTERS.length * (cH + rowGap) + 6);
      // Yearly P&L on top (full-width)
      kpiCard(M, cursorY, CONTENT_W, 50, "FY (YTD) Net P&L  -  Q1 + Q2 + Q3 + Q4",
        pnlStr(totals.fyPnL), "ROI " + roiStr(mroi(totals.fyPnL)), CYAN, grM(totals.fyPnL));
      cursorY += 50 + rowGap;
      // One row per quarter, four cards each (three months + the quarter total)
      const gx = 10, cW = (CONTENT_W - 3 * gx) / 4;
      const drawRow = (arr, ry) => arr.forEach((m, i) => kpiCard(
        M + i * (cW + gx), ry, cW, cH, m[0], pnlStr(m[1]), "ROI " + roiStr(mroi(m[1])),
        m[2] ? CYAN : grM(m[1]), grM(m[1])));
      drawRow([["April", totals.aprPnL], ["May", totals.mayPnL], ["June", totals.junPnL], ["Q1 Total", totals.q1PnL, true]], cursorY);
      drawRow([["July", totals.julPnL], ["August", totals.augPnL], ["September", totals.sepPnL], ["Q2 Total", totals.q2PnL, true]], cursorY + cH + rowGap);
      drawRow([["October", totals.octPnL], ["November", totals.novPnL], ["December", totals.decPnL], ["Q3 Total", totals.q3PnL, true]], cursorY + 2 * (cH + rowGap));
      drawRow([["January", totals.janPnL], ["February", totals.febPnL], ["March", totals.marPnL], ["Q4 Total", totals.q4PnL, true]], cursorY + 3 * (cH + rowGap));
      cursorY += QUARTERS.length * (cH + rowGap) + 4;
    }

    if (printSel.quarterly) {
      sectionTitle("Quarter Summary - Top / Bottom (Q1 ROI)");
      const colGap = 20, colW = (CONTENT_W - colGap) / 2;
      const leftX = M, rightX = M + colW + colGap;
      doc.setFont("helvetica", "bold"); doc.setFontSize(9);
      doc.setTextColor(GREEN[0], GREEN[1], GREEN[2]); doc.text("TOP 5 PERFORMERS", leftX, cursorY);
      doc.setTextColor(RED[0], RED[1], RED[2]); doc.text("BOTTOM 5 PERFORMERS", rightX, cursorY);
      cursorY += 8;
      const rowH = 30, rowGap = 8, gold = [212, 160, 23], slate = [100, 116, 139];
      top5.forEach((r, i) => leaderRow(leftX, cursorY + i * (rowH + rowGap), colW, i + 1,
        r.name, r.strategy || "-", roiStr(r.q1_roi), pnlStr(r.q1), true, i === 0 ? gold : slate));
      bot5.forEach((r, i) => leaderRow(rightX, cursorY + i * (rowH + rowGap), colW, i + 1,
        r.name, r.strategy || "-", roiStr(r.q1_roi), pnlStr(r.q1), false, RED));
      cursorY += 5 * (rowH + rowGap) + 6;
    }

    if (printSel.user) {
      // Mirror the User tab's search: the report covers exactly the rows on screen.
      const q = userSearch.trim();
      // Portrait A4 runs out of width past ~4 periods, so a wider pick falls
      // back to the roll-ups and says so rather than printing an unreadable grid.
      const wide = activePeriods.length > 4;
      const cols = wide ? activePeriods.filter(p => p.kind !== "month") : activePeriods;
      sectionTitle("User Performance" + (cols.length ? " (" + cols.map(p => p.label).join(" / ") + ")" : "")
        + (q ? " - filtered: " + q : ""));
      if (wide) {
        doc.setFont("helvetica", "italic"); doc.setFontSize(8); doc.setTextColor(120, 133, 152);
        doc.text("Month detail omitted here for width - the Excel export carries every selected period.", M, cursorY);
        cursorY += 14;
      }
      addTable(["#", "Code", "Name", "Strategy", "Fund", ...cols.flatMap(p => [p.label + " P&L", p.label + " ROI"])],
        userFiltered.map((r, i) => [String(userRank.get(r.code) || i + 1), r.code, r.name, r.strategy || "-", r.fund.toFixed(2),
          ...cols.flatMap(p => [pnlStr(r[p.key]), roiStr(r[p.key + "_roi"])])]),
        { 2: { cellWidth: 78 } });
    }

    if (printSel.strategy) {
      sectionTitle("Strategy Analysis");
      await addChart("rpt-strategy-pnl");
      doc.addPage(); cursorY = M;   // keep the full strategy table together on its own page
      addTable(["Strategy", "Accounts", "Fund (Cr)", "Q1 Net P&L", "Q1 ROI %"],
        strategyData.map(s => [s.strategy, String(s.count), s.fund.toFixed(2), pnlStr(s.pnl), s.roi.toFixed(2) + "%"]),
        { 0: { cellWidth: 130, fontStyle: "bold", textColor: [20, 30, 50] } });
    }

    if (printSel.cash) {
      sectionTitle("Cash / ETF / ATS");
      addTable(["#", "Code", "Name", "Strategy", "Fund", "Apr", "May", "Jun", "Q1 P&L", "Q1 ROI"],
        cashRanked.map((r, i) => [String(i + 1), r.code, r.name, r.strategy || "-", r.fund.toFixed(2),
          pnlStr(r.apr), pnlStr(r.may), pnlStr(r.jun), pnlStr(r.q1), roiStr(r.q1_roi)]),
        { 2: { cellWidth: 90 } });
    }

    // Footer page numbers
    const pages = doc.internal.getNumberOfPages();
    for (let p = 1; p <= pages; p++) {
      doc.setPage(p);
      doc.setFontSize(8); doc.setTextColor(150, 160, 175);
      doc.text("Quant Strategy FY2026-27  -  Confidential", M, H - 18);
      doc.text("Page " + p + " / " + pages, W - M - 55, H - 18);
    }
    doc.save("Quant_Dashboard_Report_FY2026-27.pdf");
  } finally { /* theme is restored by the report effect */ }
};

// ── Summary stats ──
const totals = useMemo(() => {
  const normalSection = DATA_ALL.filter(r => r.group === 1);
  const totalFund = normalSection.reduce((s, r) => s + r.fund, 0);
  const aprPnL = normalSection.reduce((s, r) => s + r.apr, 0);
  const mayPnL = normalSection.reduce((s, r) => s + r.may, 0);
  const junPnL = normalSection.reduce((s, r) => s + r.jun, 0);
  const q1PnL = aprPnL + mayPnL + junPnL;
  const q1ROI = totalFund > 0 ? q1PnL / (totalFund * 1e7) : 0;
  const annROI = q1ROI * ANN_FACTOR;
  const annPnL = q1PnL * ANN_FACTOR;
  // Q2 (Jul–Sep)
  const julPnL = normalSection.reduce((s, r) => s + r.jul, 0);
  const augPnL = normalSection.reduce((s, r) => s + r.aug, 0);
  const sepPnL = normalSection.reduce((s, r) => s + r.sep, 0);
  const q2PnL = julPnL + augPnL + sepPnL;
  const q2ROI = totalFund > 0 ? q2PnL / (totalFund * 1e7) : 0;
  // Q3 (Oct–Dec)
  const octPnL = normalSection.reduce((s, r) => s + r.oct, 0);
  const novPnL = normalSection.reduce((s, r) => s + r.nov, 0);
  const decPnL = normalSection.reduce((s, r) => s + r.dec, 0);
  const q3PnL = octPnL + novPnL + decPnL;
  const q3ROI = totalFund > 0 ? q3PnL / (totalFund * 1e7) : 0;
  // Q4 (Jan–Mar) and full-year-to-date (Q1 + Q2 + Q3 + Q4)
  const janPnL = normalSection.reduce((s, r) => s + r.jan, 0);
  const febPnL = normalSection.reduce((s, r) => s + r.feb, 0);
  const marPnL = normalSection.reduce((s, r) => s + r.mar, 0);
  const q4PnL = janPnL + febPnL + marPnL;
  const q4ROI = totalFund > 0 ? q4PnL / (totalFund * 1e7) : 0;
  const fyPnL = q1PnL + q2PnL + q3PnL + q4PnL;
  const fyROI = totalFund > 0 ? fyPnL / (totalFund * 1e7) : 0;
  const winners = normalSection.filter(r => r.q1 > 0).length;
  const losers = normalSection.filter(r => r.q1 < 0).length;
  const count = normalSection.length;
  // Per-month roll-up keyed by month key — drives the quarter dropdown and the
  // current-month tile without hardcoding another `xxxPnL` per month.
  const byMonth = monthAgg(normalSection, totalFund);
  return { totalFund, aprPnL, mayPnL, junPnL, q1PnL, q1ROI, annROI, annPnL,
    julPnL, augPnL, sepPnL, q2PnL, q2ROI,
    octPnL, novPnL, decPnL, q3PnL, q3ROI,
    janPnL, febPnL, marPnL, q4PnL, q4ROI, fyPnL, fyROI, winners, losers, count, byMonth };
}, []);

// Cash / ETF accounts sitting inside the headline totals (group 1 includes
// them; the F&O tables below do not). Drives the scope note under the KPI row.
const cashScope = useMemo(() => {
  const rows = DATA_ALL.filter(r => r.group === 1 && r.isCash);
  return {
    count: rows.length,
    fund: rows.reduce((s, r) => s + r.fund, 0),
    fy: rows.reduce((s, r) => s + r.year, 0),
  };
}, []);

// Current-month KPI tile, and the open quarter card's dropdown contents.
const currentMonth = useMemo(() => latestMonth(totals.byMonth), [totals]);
const quarterDetail = useMemo(
  () => buildQuarterDetail(openQuarter, totals.byMonth, totals.totalFund),
  [openQuarter, totals]);

// Only the open card renders a panel, so one shared node is enough.
const quarterDropdown = quarterDetail
  ? <QuarterMonths detail={quarterDetail} totalFund={totals.totalFund} />
  : null; // ── Month bar data (top 20 by absolute PnL) ──
    const monthKey=selectedMonth; const monthROIKey=selectedMonth + "_roi"; const barData=useMemo(()=> {
    const sorted = [...DATA]
    .filter(r => Math.abs(r[monthKey]) > 0)
    .sort((a, b) => {
    if (sortBy === "roi") return b[monthROIKey] - a[monthROIKey];
    return b[monthKey] - a[monthKey];
    })
    .slice(0, 25);
    return sorted.map(r => ({
    name: r.name,
    fullName: r.name,
    pnl: r[monthKey],
    roi: +(r[monthROIKey] * 100).toFixed(2), // actual ROI (monthly or Q1), no projection
    fund: r.fund,
    }));
    }, [selectedMonth, sortBy, monthKey, monthROIKey]);

    // ── Best/Worst performers Q1 ──
    const ranked = useMemo(() => [...DATA]
    .filter(r => !r.isCash && r.q1 !== 0)
    .sort((a, b) => b.q1_roi - a.q1_roi), []);

    // User tab search — matches code, name or strategy. Drives both the table
    // rows and "Export User Sheet", so the export always mirrors what is shown.
    const userQuery = userSearch.trim().toLowerCase();
    const userFiltered = useMemo(() => !userQuery ? ranked : ranked.filter(r =>
        (r.code || "").toLowerCase().includes(userQuery) ||
        (r.name || "").toLowerCase().includes(userQuery) ||
        (r.strategy || "").toLowerCase().includes(userQuery)), [ranked, userQuery]);

    // Keep the "#" column showing the account's true Q1-ROI rank while filtered.
    const userRank = useMemo(() => new Map(ranked.map((r, i) => [r.code, i + 1])), [ranked]);

    // ── Period filter (User tab) ──
    const activePeriods = useMemo(() => PERIODS.filter(p => periodSel[p.key]), [periodSel]);
    const allPeriodsOn = activePeriods.length === PERIODS.length;
    const setPeriods = (pred) => setPeriodSel(Object.fromEntries(PERIODS.map(p => [p.key, pred(p)])));
    const togglePeriod = (k) => setPeriodSel(s => ({ ...s, [k]: !s[k] }));

    // ── Quarter groups ──
    // One button per quarter switches its three months AND the quarter total
    // together, so a quarter leaves the table in one click instead of four.
    // "mixed" means some of the group is showing; clicking then fills it in.
    const groupState = (g) => {
      const on = g.keys.filter(k => periodSel[k]).length;
      return on === 0 ? "off" : on === g.keys.length ? "on" : "mixed";
    };
    const setGroup = (g, on) =>
      setPeriodSel(s => { const next = { ...s }; g.keys.forEach(k => { next[k] = on; }); return next; });
    const toggleGroup = (g) => setGroup(g, groupState(g) !== "on");

    // Header spans: walk the visible periods and collapse each consecutive run
    // of one group into a single cell. PERIODS is already in quarter order, so
    // every run is contiguous.
    const periodSpans = useMemo(() => {
      const runs = [];
      activePeriods.forEach(p => {
        const g = GROUP_BY_PERIOD(p);
        const last = runs[runs.length - 1];
        if (last && last.group === g) last.count++;
        else runs.push({ group: g, count: 1 });
      });
      return runs;
    }, [activePeriods]);

    // Excel columns follow the picker: identity stays, period pairs come and go.
    const userExportCols = useMemo(() => [
      ...COLS_ACCOUNT_FULL.slice(0, 4),
      ...activePeriods.flatMap(p => [
        { key: p.key, label: `${p.label} P&L`, align: "right", numFmt: PNL_FMT, colorCode: true },
        { key: p.key + "_roi", label: `${p.label} ROI`, align: "right", numFmt: ROI_FMT, colorCode: true },
      ]),
    ], [activePeriods]);

    const top5 = useMemo(() => ranked
        .filter(r => {
            const n = r.name.toLowerCase();
            return !n.includes("jinesh jain") && !n.includes("ramakar jha");
        })
        .slice(0, 5), [ranked]);

    const bot5 = useMemo(() => ranked
        .filter(r => {
            const n = r.name.toLowerCase();
            return !n.includes("jinesh jain") && !n.includes("ramakar jha");
        })
        .slice(-5).reverse(), [ranked]);

    // ── Best/Worst performers Q2 (F&O) ──
    const q2Ranked = useMemo(() => [...DATA]
    .filter(r => !r.isCash && r.q2 !== 0)
    .sort((a, b) => b.q2_roi - a.q2_roi), []);

    const q2Top5 = useMemo(() => q2Ranked
        .filter(r => {
            const n = r.name.toLowerCase();
            return !n.includes("jinesh jain") && !n.includes("ramakar jha");
        })
        .slice(0, 5), [q2Ranked]);

    const q2Bot5 = useMemo(() => q2Ranked
        .filter(r => {
            const n = r.name.toLowerCase();
            return !n.includes("jinesh jain") && !n.includes("ramakar jha");
        })
        .slice(-5).reverse(), [q2Ranked]);

    // ── Best/Worst performers Q3 (F&O) ──
    const q3Ranked = useMemo(() => [...DATA]
    .filter(r => !r.isCash && r.q3 !== 0)
    .sort((a, b) => b.q3_roi - a.q3_roi), []);

    const q3Top5 = useMemo(() => q3Ranked
        .filter(r => {
            const n = r.name.toLowerCase();
            return !n.includes("jinesh jain") && !n.includes("ramakar jha");
        })
        .slice(0, 5), [q3Ranked]);

    const q3Bot5 = useMemo(() => q3Ranked
        .filter(r => {
            const n = r.name.toLowerCase();
            return !n.includes("jinesh jain") && !n.includes("ramakar jha");
        })
        .slice(-5).reverse(), [q3Ranked]);

    // ── Best/Worst performers Q4 (F&O) ──
    const q4Ranked = useMemo(() => [...DATA]
    .filter(r => !r.isCash && r.q4 !== 0)
    .sort((a, b) => b.q4_roi - a.q4_roi), []);

    const q4Top5 = useMemo(() => q4Ranked
        .filter(r => {
            const n = r.name.toLowerCase();
            return !n.includes("jinesh jain") && !n.includes("ramakar jha");
        })
        .slice(0, 5), [q4Ranked]);

    const q4Bot5 = useMemo(() => q4Ranked
        .filter(r => {
            const n = r.name.toLowerCase();
            return !n.includes("jinesh jain") && !n.includes("ramakar jha");
        })
        .slice(-5).reverse(), [q4Ranked]);

    // ── Best/Worst performers Q1 (Cash) ──
    // Filtered on the full year, not Q1, so an account that only traded in
    // Jul–Sep still reaches the charts and the detail table.
    const cashRanked = useMemo(() => [...DATA_CASH]
    .filter(r => r.year !== 0)
    .sort((a, b) => b.q1_roi - a.q1_roi), []);

    // Same set ordered by FY ROI, for the Cash tab's full-year ranking.
    const cashRankedFY = useMemo(() => [...cashRanked]
    .sort((a, b) => b.year_roi - a.year_roi), [cashRanked]);

    const cashTop5 = cashRanked.slice(0, 5);
    const cashBot5 = cashRanked.slice(-5).reverse();

    // ── Strategy summary ──
    const strategyData = useMemo(() => {
    const map = {};
    DATA.forEach(r => {
    const s = r.strategy || "Unclassified";
    if (!map[s]) map[s] = { strategy: s, pnl: 0, fund: 0, count: 0 };
    map[s].pnl += r.q1;
    map[s].fund += r.fund;
    map[s].count++;
    });
    return Object.values(map)
    .sort((a, b) => b.pnl - a.pnl)
    .map(s => ({ ...s, roi: s.fund > 0 ? (s.pnl / (s.fund * 1e7)) * 100 : 0 }));
    }, []);

    // ── Monthly trend (Apr–Mar; later months appear once data lands) ──
    const roiOf = (p) => totals.totalFund > 0 ? p / (totals.totalFund * 1e7) : 0;
    const trendData = [
    { month: "Apr", pnl: totals.aprPnL, roi: roiOf(totals.aprPnL) },
    { month: "May", pnl: totals.mayPnL, roi: roiOf(totals.mayPnL) },
    { month: "Jun", pnl: totals.junPnL, roi: roiOf(totals.junPnL) },
    { month: "Jul", pnl: totals.julPnL, roi: roiOf(totals.julPnL) },
    { month: "Aug", pnl: totals.augPnL, roi: roiOf(totals.augPnL) },
    { month: "Sep", pnl: totals.sepPnL, roi: roiOf(totals.sepPnL) },
    { month: "Oct", pnl: totals.octPnL, roi: roiOf(totals.octPnL) },
    { month: "Nov", pnl: totals.novPnL, roi: roiOf(totals.novPnL) },
    { month: "Dec", pnl: totals.decPnL, roi: roiOf(totals.decPnL) },
    { month: "Jan", pnl: totals.janPnL, roi: roiOf(totals.janPnL) },
    { month: "Feb", pnl: totals.febPnL, roi: roiOf(totals.febPnL) },
    { month: "Mar", pnl: totals.marPnL, roi: roiOf(totals.marPnL) },
    ];

    // ROI trend. A month with nothing booked carries roi:null rather than 0 —
    // plotting it at zero would claim a 0.00% return that was never earned.
    const roiTrend = useMemo(() => FY_MONTHS.map(m => ({
      month: m.short,
      label: m.label,
      hasData: totals.byMonth[m.key].hasData,
      roi: totals.byMonth[m.key].hasData ? totals.byMonth[m.key].roi : null,
      pnl: totals.byMonth[m.key].pnl,
    })), [totals]);

    const roiStats = useMemo(() => {
      const live = roiTrend.filter(d => d.hasData);
      if (!live.length) return null;
      return {
        best: live.reduce((a, b) => (b.roi > a.roi ? b : a)),
        worst: live.reduce((a, b) => (b.roi < a.roi ? b : a)),
        avg: live.reduce((s, d) => s + d.roi, 0) / live.length,
        months: live.length,
        pending: roiTrend.filter(d => !d.hasData).map(d => d.label),
      };
    }, [roiTrend]);

    // 8px markers with a 2px surface ring, and a direct label on the best and
    // worst months only — a number on every point reads as noise.
    const RoiDot = (props) => {
      const { cx, cy, payload } = props;
      if (cx == null || cy == null || !payload || !payload.hasData) return null;
      const isBest  = roiStats && payload.month === roiStats.best.month;
      const isWorst = roiStats && payload.month === roiStats.worst.month;
      const mark = isBest || isWorst;
      return (
        <g>
          <circle cx={cx} cy={cy} r={mark ? 5 : 4} fill={SERIES} stroke={CARD} strokeWidth={2} />
          {mark && (
          <text x={cx} y={isBest ? cy - 13 : cy + 21} textAnchor="middle" fill={AXIS_C}
            fontSize={11} fontWeight={700}>{fmtROI(payload.roi)}</text>
          )}
        </g>
      );
    };

    // Pairs the month's ROI with the rupee figure behind it, so the reader does
    // not have to cross-reference the P&L chart to size the move.
    const RoiTooltip = ({ active, payload }) => {
      if (!active || !payload?.length) return null;
      const d = payload[0].payload;
      const row = (k, v) => (
        <div style={{ color: MUTED_C, display: "flex", justifyContent: "space-between", gap: 16 }}>
          <span>{k}</span>
          <span style={{ color: "var(--text)", fontWeight: 700, fontFamily: "'DM Mono', monospace" }}>{v}</span>
        </div>
      );
      return (
        <div style={{ background: TIP_BG, border: `1px solid ${TIP_BORDER}`, borderRadius: 8,
          padding: "10px 14px", fontSize: 12, minWidth: 150 }}>
          <div style={{ color: "var(--text)", fontWeight: 700, marginBottom: 5 }}>{d.label}</div>
          {d.hasData
            ? <>{row("ROI", fmtROI(d.roi))}{row("Net P&L", fmtSign(d.pnl))}</>
            : <div style={{ color: "var(--muted2)" }}>Not booked yet</div>}
        </div>
      );
    };

    const tabs = [
    { id: "monthly", label: "Monthly Report" },
    { id: "quarterly", label: "Quarter Summary" },
    { id: "user", label: "User Performance" },
    { id: "strategy", label: "Strategy Analysis" },
    { id: "cash", label: "💰 Cash / ETF / ATS" },
    ];

    const tabStyle = (id) => ({
    padding: "9px 20px", borderRadius: 8, cursor: "pointer", fontWeight: 700,
    fontSize: 13, border: "none", letterSpacing: 0.5,
    background: view === id ? ACCENT : "transparent",
    color: view === id ? "#000" : "var(--muted)",
    transition: "all 0.2s",
    });

    const sectionHead = (title) => (
    <div style={{ color: ACCENT, fontSize: 13, fontWeight: 800, letterSpacing: 3, textTransform: "uppercase" ,
        marginBottom: 16, borderBottom: `1px solid ${BORDER}`, paddingBottom: 8 }}>
        {title}
    </div>
    );

    return (
    <div style={{ background: BG, minHeight: "100vh" , fontFamily: "'DM Sans', sans-serif" , color: "var(--text)" ,
        padding: "0 0 60px" }}>
        <link
            href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;700;800&family=DM+Mono:wght@400;500;700&display=swap"
            rel="stylesheet" />


        {/* Header */}
        <div style={{ background: "var(--header-bg)", borderBottom: `1px solid ${BORDER}`, padding: "24px 32px 20px" }}>
            <div style={{ display: "flex" , alignItems: "center" , justifyContent: "space-between" , flexWrap: "wrap" ,
                gap: 12 }}>
                <div>
                    <div style={{ display: "flex" , alignItems: "center" , gap: 12, marginBottom: 4 }}>
                        <div style={{ width: 8, height: 36, background: ACCENT, borderRadius: 4 }} />
                        <div>
                            <h1 style={{ margin: 0, fontSize: 26, fontWeight: 800, letterSpacing: -0.5 }}>Quant Strategy
                                Dashboard</h1>
                            <div style={{ color: "var(--muted2)" , fontSize: 12, marginTop: 2 }}>FY 2026–27 · Q1 + Q2 + Q3 + Q4
                                Performance Report · April 2026 – March 2027</div>
                        </div>
                    </div>
                </div>
                <div className="no-print" style={{ display: "flex" , gap: 10, alignItems: "center" }}>
                    <button
                        onClick={() => setShowPrintModal(true)}
                        title="Generate a PDF report of selected sections"
                        style={{
                            display: "flex", alignItems: "center", gap: 8,
                            background: "rgba(167, 139, 250, 0.12)",
                            border: "1px solid var(--violet)", color: "var(--violet)",
                            borderRadius: 8, padding: "9px 16px", cursor: "pointer",
                            fontSize: 12, fontWeight: 700, transition: "all 0.2s ease-in-out", outline: "none"
                        }}
                        onMouseEnter={(e) => { e.currentTarget.style.background = "var(--violet)"; e.currentTarget.style.color = "#000"; }}
                        onMouseLeave={(e) => { e.currentTarget.style.background = "rgba(167, 139, 250, 0.12)"; e.currentTarget.style.color = "var(--violet)"; }}
                    >
                        <span style={{ fontSize: 14 }}>📄</span> Report
                    </button>
                    <button
                        onClick={() => setShowExportModal(true)}
                        style={{
                            display: "flex",
                            alignItems: "center",
                            gap: 8,
                            background: "rgba(0, 229, 255, 0.1)",
                            border: `1px solid ${ACCENT}`,
                            color: ACCENT,
                            borderRadius: 8,
                            padding: "9px 16px",
                            cursor: "pointer",
                            fontSize: 12,
                            fontWeight: 700,
                            transition: "all 0.2s ease-in-out",
                            boxShadow: "0 0 10px rgba(0, 229, 255, 0.05)",
                            outline: "none"
                        }}
                        onMouseEnter={(e) => {
                            e.currentTarget.style.background = ACCENT;
                            e.currentTarget.style.color = "#000";
                            e.currentTarget.style.boxShadow = `0 0 15px ${ACCENT}66`;
                        }}
                        onMouseLeave={(e) => {
                            e.currentTarget.style.background = "rgba(0, 229, 255, 0.1)";
                            e.currentTarget.style.color = ACCENT;
                            e.currentTarget.style.boxShadow = "0 0 10px rgba(0, 229, 255, 0.05)";
                        }}
                    >
                        <span style={{ fontSize: 14 }}>📥</span> Export Excel
                    </button>

                    <button
                        className="theme-toggle"
                        onClick={() => setTheme((t) => (t === 'dark' ? 'light' : 'dark'))}
                        aria-label="Toggle light / dark theme"
                        title="Toggle light / dark theme"
                    >
                        {theme === 'dark' ? '☀️ Light' : '🌙 Dark'}
                    </button>

                    <div style={{ background: totals.fyPnL>= 0 ? "rgba(34,197,94,0.15)" : "rgba(244,63,94,0.15)",
                        border: `1px solid ${totals.fyPnL >= 0 ? POS : NEG}`, borderRadius: 8, padding: "8px 16px",
                        textAlign: "center" }}>
                        <div style={{ fontSize: 10, color: "var(--muted)" , fontWeight: 700, letterSpacing: 2 }}>FY NET P&L
                            (YTD)</div>
                        <div style={{ fontSize: 20, fontWeight: 800, color: totals.fyPnL>= 0 ? POS : NEG, fontFamily:
                            "'DM Mono', monospace" }}>{fmtSign(totals.fyPnL)}</div>
                    </div>
                </div>
            </div>

            {/* KPI Row */}
            {(!printMode || printSel.summary) && (
            <div className="print-section" style={{ display: "grid" , gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))" , gap: 12,
                marginTop: 20 }}>
                <StatCard label="Total AUM" value={fmtFund(totals.totalFund)}
                    sub="Total Utilized Fund" color={ACCENT} />
                <StatCard label="Q1 Net P&L" value={fmtSign(totals.q1PnL)} sub={`ROI ${fmtROI(totals.q1ROI)} · Apr–Jun`}
                    color={totals.q1PnL>= 0 ? POS : NEG}
                    onClick={printMode ? undefined : () => toggleQuarter("q1")} hint="Monthly split"
                    open={openQuarter === "q1"} dropdown={quarterDropdown} />
                <StatCard label="Q2 Net P&L" value={fmtSign(totals.q2PnL)} sub={`ROI ${fmtROI(totals.q2ROI)} · Jul–Sep`}
                    color={totals.q2PnL>= 0 ? POS : NEG}
                    onClick={printMode ? undefined : () => toggleQuarter("q2")} hint="Monthly split"
                    open={openQuarter === "q2"} dropdown={quarterDropdown} />
                <StatCard label="Q3 Net P&L" value={fmtSign(totals.q3PnL)} sub={`ROI ${fmtROI(totals.q3ROI)} · Oct–Dec`}
                    color={totals.q3PnL>= 0 ? POS : NEG}
                    onClick={printMode ? undefined : () => toggleQuarter("q3")} hint="Monthly split"
                    open={openQuarter === "q3"} dropdown={quarterDropdown} />
                <StatCard label="Q4 Net P&L" value={fmtSign(totals.q4PnL)} sub={`ROI ${fmtROI(totals.q4ROI)} · Jan–Mar`}
                    color={totals.q4PnL>= 0 ? POS : NEG}
                    onClick={printMode ? undefined : () => toggleQuarter("q4")} hint="Monthly split"
                    open={openQuarter === "q4"} dropdown={quarterDropdown} />
                <StatCard label="FY Net P&L (YTD)" value={fmtSign(totals.fyPnL)} sub={`ROI ${fmtROI(totals.fyROI)} · Q1 + Q2 + Q3 + Q4`}
                    color={totals.fyPnL>= 0 ? POS : NEG}
                    onClick={printMode ? undefined : () => toggleQuarter("fy")} hint="All months"
                    open={openQuarter === "fy"} dropdown={quarterDropdown} />
                <StatCard label={`${currentMonth.label} P&L`} value={fmtSign(totals.byMonth[currentMonth.key].pnl)}
                    sub={`ROI ${fmtROI(totals.byMonth[currentMonth.key].roi)} · Current month`}
                    color={totals.byMonth[currentMonth.key].pnl >= 0 ? POS : NEG} />
                <StatCard label="Winners / Losers" value={`${totals.winners} / ${totals.losers}`}
                    sub={`${totals.count} total accounts`} color="#a78bfa" />
                {/* Browser print can't open popups — lay every month out flat so the
                    printed summary stays complete. */}
                {printMode && FY_MONTHS.map(m => (
                <StatCard key={m.key} label={`${m.label} P&L`} value={fmtSign(totals.byMonth[m.key].pnl)}
                    sub={fmtROI(totals.byMonth[m.key].roi)}
                    color={totals.byMonth[m.key].pnl >= 0 ? POS : NEG} />
                ))}
            </div>
            )}

            {/* Scope note — these headline figures are the whole book. The F&O
                tables and charts below deliberately leave Cash / ETF out, so the
                two sets of numbers do not tie out. */}
            {(!printMode || printSel.summary) && (
            <div style={{ color: "var(--muted2)", fontSize: 11, marginTop: 10 }}>
                Covers all {totals.count} accounts, <strong>including</strong> Cash / ETF / ATS
                ({fmtFund(cashScope.fund)} AUM, FY {fmtSign(cashScope.fy)}). The F&O tables and charts
                below exclude them — see the Cash / ETF / ATS tab.
            </div>
            )}
        </div>

        {/* Tabs */}
        <div className="no-print" style={{ padding: "16px 32px 0" , display: "flex" , gap: 6, borderBottom: `1px solid ${BORDER}`,
            background: "var(--panel)" }}>
            {tabs.map(t => (
            <button key={t.id} style={tabStyle(t.id)} onClick={()=> setView(t.id)}>{t.label}</button>
            ))}
        </div>

        <div style={{ padding: "28px 32px" }}>

            {/* ── MONTHLY ── */}
            {showSection("monthly") && (
            <div className="print-section">
                <div className="no-print" style={{ display: "flex", justifyContent: "flex-end", marginBottom: 12 }}>
                    <ExportBtn onClick={exportMonthlySheet} label="Export Monthly Sheet" />
                </div>
                {sectionHead("Monthly P&L Trend")}
                <div style={{ display: "grid" , gridTemplateColumns: "1fr 1fr" , gap: 24, marginBottom: 32 }}>
                    <div id="rpt-monthly-pnl" style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                        <div style={{ color: MUTED_C , fontSize: 12, fontWeight: 700, marginBottom: 14 }}>MONTHLY NET
                            P&L (₹)</div>
                        <ResponsiveContainer width="100%" height={220}>
                            <BarChart data={trendData} barSize={24}>
                                <CartesianGrid stroke={BORDER} vertical={false} />
                                <XAxis dataKey="month" tick={{ fill: MUTED_C , fontSize: 12 }} axisLine={false}
                                    tickLine={false} />
                                <YAxis tick={{ fill: MUTED_C , fontSize: 11 }} tickFormatter={v=> fmt(v)}
                                    axisLine={false} tickLine={false} />
                                    <Tooltip content={<CustomTooltip />} />
                                    <ReferenceLine y={0} stroke={AXIS_C} strokeWidth={1} />
                                    <Bar dataKey="pnl" name="Net P&L" radius={[4, 4, 0, 0]}>
                                        {trendData.map((d, i) => <Cell key={i} fill={d.pnl>= 0 ? POS : NEG} />)}
                                    </Bar>
                            </BarChart>
                        </ResponsiveContainer>
                    </div>
                    <div id="rpt-monthly-roi" style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline",
                            gap: 12, flexWrap: "wrap" }}>
                            <div style={{ color: MUTED_C , fontSize: 12, fontWeight: 700 }}>MONTHLY ROI (%)</div>
                            <div style={{ color: "var(--muted2)", fontSize: 11 }}>on {fmtFund(totals.totalFund)} AUM</div>
                        </div>
                        {/* Headline reads without hovering — the tooltip enhances, never gates. */}
                        {roiStats && (
                        <div style={{ display: "flex", gap: 22, flexWrap: "wrap", margin: "12px 0 2px" }}>
                            {[["Best", roiStats.best.label, fmtROI(roiStats.best.roi)],
                              ["Worst", roiStats.worst.label, fmtROI(roiStats.worst.roi)],
                              ["Average", `${roiStats.months} months booked`, fmtROI(roiStats.avg)]].map(([k, sub, v]) => (
                            <div key={k}>
                                <div style={{ color: "var(--muted2)", fontSize: 9, fontWeight: 700, letterSpacing: 1,
                                    textTransform: "uppercase" }}>{k}</div>
                                <div style={{ color: "var(--text)", fontSize: 14, fontWeight: 800,
                                    fontFamily: "'DM Mono', monospace" }}>{v}</div>
                                <div style={{ color: "var(--muted2)", fontSize: 10 }}>{sub}</div>
                            </div>
                            ))}
                        </div>
                        )}
                        <ResponsiveContainer width="100%" height={218}>
                            <AreaChart data={roiTrend} margin={{ top: 20, right: 14, left: 0, bottom: 0 }}>
                                <defs>
                                    <linearGradient id="roiWash" x1="0" y1="0" x2="0" y2="1">
                                        <stop offset="0%" stopColor={SERIES} stopOpacity={0.20} />
                                        <stop offset="100%" stopColor={SERIES} stopOpacity={0} />
                                    </linearGradient>
                                </defs>
                                <CartesianGrid stroke={BORDER} vertical={false} />
                                <XAxis dataKey="month" tick={{ fill: MUTED_C , fontSize: 12 }} axisLine={false}
                                    tickLine={false} />
                                <YAxis tick={{ fill: MUTED_C , fontSize: 11 }} tickFormatter={v=> `${(v*100).toFixed(2)}%`}
                                    axisLine={false} tickLine={false} width={58} />
                                    <Tooltip content={<RoiTooltip />} cursor={{ stroke: MUTED_C, strokeWidth: 1 }} />
                                    {roiStats && (
                                    <ReferenceLine y={roiStats.avg} stroke={MUTED_C} strokeDasharray="4 4"
                                        label={{ value: `avg ${fmtROI(roiStats.avg)}`, position: "insideTopRight",
                                        fill: MUTED_C, fontSize: 10, fontWeight: 700 }} />
                                    )}
                                    <ReferenceLine y={0} stroke={AXIS_C} strokeWidth={1} />
                                    <Area type="monotone" dataKey="roi" name="ROI" stroke={SERIES} strokeWidth={2}
                                        strokeLinecap="round" strokeLinejoin="round" fill="url(#roiWash)"
                                        baseValue={0} connectNulls={false} isAnimationActive={false}
                                        dot={<RoiDot />} activeDot={{ r: 6, fill: SERIES, stroke: CARD, strokeWidth: 2 }} />
                            </AreaChart>
                        </ResponsiveContainer>
                        {roiStats && roiStats.pending.length > 0 && (
                        <div style={{ color: "var(--muted2)", fontSize: 10, marginTop: 6 }}>
                            {roiStats.pending.join(", ")} not booked yet — the line stops rather than plotting 0.00%.
                        </div>
                        )}
                    </div>
                </div>

                {/* Month selector + bar chart */}
                {sectionHead("Per-User Performance by Period")}
                <div style={{ display: "flex" , gap: 10, marginBottom: 16, alignItems: "center" , flexWrap: "wrap" }}>
                    {[{ id: "apr", label: "April" }, { id: "may", label: "May" }, { id: "jun", label: "June" },
                    { id: "q1", label: "Q1 Total" }, { id: "jul", label: "July" }, { id: "aug", label: "Aug" },
                    { id: "sep", label: "Sep" }, { id: "q2", label: "Q2 Total" },
                    { id: "oct", label: "Oct" }, { id: "nov", label: "Nov" },
                    { id: "dec", label: "Dec" }, { id: "q3", label: "Q3 Total" },
                    { id: "jan", label: "Jan" }, { id: "feb", label: "Feb" },
                    { id: "mar", label: "Mar" }, { id: "q4", label: "Q4 Total" },
                    { id: "year", label: "Yearly (FY)" }].map(m => (
                    <button key={m.id} onClick={()=> setSelectedMonth(m.id)} style={{
                        padding: "6px 16px", borderRadius: 6, border: `1px solid ${BORDER}`, cursor: "pointer",
                        fontSize: 12, fontWeight: 700,
                        background: selectedMonth === m.id ? ACCENT : CARD, color: selectedMonth === m.id ? "#000" :
                        MUTED_C,
                        }}>{m.label}</button>
                    ))}
                    <div style={{ marginLeft: "auto" , display: "flex" , gap: 8 }}>
                        <span style={{ color: MUTED_C , fontSize: 12, alignSelf: "center" }}>Sort:</span>
                        {["roi", "pnl"].map(s => (
                        <button key={s} onClick={()=> setSortBy(s)} style={{
                            padding: "6px 14px", borderRadius: 6, border: `1px solid ${BORDER}`, cursor: "pointer",
                            fontSize: 12,
                            background: sortBy === s ? BORDER : "transparent", color: sortBy === s ? ACCENT :
                            MUTED_C,
                            }}>{s.toUpperCase()}</button>
                        ))}
                    </div>
                </div>

                <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                    <ResponsiveContainer width="100%" height={420}>
                        <BarChart data={barData} layout="vertical" barSize={16} margin={{ left: 160 }}>
                            <CartesianGrid strokeDasharray="3 3" stroke={BORDER} horizontal={false} />
                            <XAxis type="number" tick={{ fill: MUTED_C , fontSize: 11 }} tickFormatter={v=> fmt(v)}
                                axisLine={false} tickLine={false} />
                                <YAxis type="category" dataKey="name" tick={{ fill: AXIS_C , fontSize: 12 }}
                                    interval={0} width={160} axisLine={false} tickLine={false} />
                                <Tooltip content={({ active, payload, label })=> {
                                    if (!active || !payload?.length) return null;
                                    const d = payload[0]?.payload;
                                    return (
                                    <div style={{ background: TIP_BG , border: `1px solid ${TIP_BORDER}`, borderRadius:
                                        8, padding: "10px 14px" , fontSize: 12 }}>
                                        <div style={{ color: ACCENT, fontWeight: 700, marginBottom: 4 }}>{d?.fullName}
                                        </div>
                                        <div style={{ color: d?.pnl>= 0 ? POS : NEG }}>P&L: {fmt(d?.pnl)}</div>
                                        <div style={{ color: d?.roi>= 0 ? POS : NEG }}>ROI: {d?.roi?.toFixed(2)}%
                                        </div>
                                        <div style={{ color: MUTED_C }}>Fund: ₹{d?.fund} Cr</div>
                                    </div>
                                    );
                                    }} />
                                    <ReferenceLine x={0} stroke={BORDER} />
                                    <Bar dataKey="pnl" name="P&L" radius={[0, 4, 4, 0]}>
                                        {barData.map((d, i) => <Cell key={i} fill={d.pnl>= 0 ? POS : NEG} />)}
                                    </Bar>
                        </BarChart>
                    </ResponsiveContainer>
                </div>
            </div>
            )}

            {/* ── QUARTERLY ── */}
            {showSection("quarterly") && (
            <div className="print-section">
                <div className="no-print" style={{ display: "flex", justifyContent: "flex-end", marginBottom: 12 }}>
                    <ExportBtn onClick={exportQuarterSheet} label="Export Quarter Sheet" />
                </div>
                {sectionHead("Q1 2026–27 Consolidated Report (Apr + May + Jun)")}

                {/* Best vs Worst */}
                <div style={{ display: "grid" , gridTemplateColumns: "1fr 1fr" , gap: 24, marginBottom: 28 }}>
                    {/* Top 5 */}
                    <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                        <div style={{ color: POS, fontSize: 12, fontWeight: 800, letterSpacing: 2, marginBottom: 14 }}>
                            🏆 TOP 5 PERFORMERS — Q1 ROI</div>
                        {top5.map((r, i) => (
                        <div key={r.code} style={{ display: "flex" , justifyContent: "space-between" ,
                            alignItems: "center" , padding: "10px 0" , borderBottom: i < top5.length - 1 ? `1px solid ${BORDER}`
                            : "none" }}>
                            <div style={{ display: "flex" , gap: 10, alignItems: "center" }}>
                                <div style={{ width: 26, height: 26, borderRadius: "50%" , background: POS,
                                    color: "#000" , fontWeight: 800, fontSize: 12, display: "flex" ,
                                    alignItems: "center" , justifyContent: "center" }}>{i + 1}</div>
                                <div>
                                    <div style={{ fontWeight: 700, fontSize: 15, color: "var(--text)" }}>{r.name}</div>
                                    <div style={{ color: MUTED2_C , fontSize: 11 }}>{r.strategy || "—"} · {fmtFund(r.fund)}
                                    </div>
                                </div>
                            </div>
                            <div style={{ textAlign: "right" }}>
                                <div style={{ color: POS, fontWeight: 800, fontFamily: "'DM Mono', monospace" ,
                                    fontSize: 14 }}>{fmtROI(r.q1_roi)}</div>
                                <div style={{ color: MUTED_C , fontSize: 11 }}>{fmtSign(r.q1)}</div>
                            </div>
                        </div>
                        ))}
                    </div>

                    {/* Bot 5 */}
                    <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                        <div style={{ color: NEG, fontSize: 12, fontWeight: 800, letterSpacing: 2, marginBottom: 14 }}>
                            ⚠️ BOTTOM 5 PERFORMERS — Q1 ROI</div>
                        {bot5.map((r, i) => (
                        <div key={r.code} style={{ display: "flex" , justifyContent: "space-between" ,
                            alignItems: "center" , padding: "10px 0" , borderBottom: i < bot5.length - 1 ? `1px solid ${BORDER}`
                            : "none" }}>
                            <div style={{ display: "flex" , gap: 10, alignItems: "center" }}>
                                <div style={{ width: 26, height: 26, borderRadius: "50%" , background: NEG,
                                    color: "#fff" , fontWeight: 800, fontSize: 12, display: "flex" ,
                                    alignItems: "center" , justifyContent: "center" }}>{i + 1}</div>
                                <div>
                                    <div style={{ fontWeight: 700, fontSize: 15, color: "var(--text)" }}>{r.name}</div>
                                    <div style={{ color: MUTED2_C , fontSize: 11 }}>{r.strategy || "—"} · {fmtFund(r.fund)}
                                    </div>
                                </div>
                            </div>
                            <div style={{ textAlign: "right" }}>
                                <div style={{ color: NEG, fontWeight: 800, fontFamily: "'DM Mono', monospace" ,
                                    fontSize: 14 }}>{fmtROI(r.q1_roi)}</div>
                                <div style={{ color: MUTED_C , fontSize: 11 }}>{fmt(r.q1)}</div>
                            </div>
                        </div>
                        ))}
                    </div>
                </div>

                {/* Best vs Worst — Q2 */}
                {sectionHead("Q2 Best / Worst Performers (Jul + Aug + Sep)")}
                {q2Ranked.length === 0 ? (
                    <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}`,
                        color: MUTED_C, fontSize: 13, marginBottom: 28 }}>
                        No Q2 trades booked yet — this will populate as July / August / September data is entered.
                    </div>
                ) : (
                <div style={{ display: "grid" , gridTemplateColumns: "1fr 1fr" , gap: 24, marginBottom: 28 }}>
                    {/* Q2 Top 5 */}
                    <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                        <div style={{ color: POS, fontSize: 12, fontWeight: 800, letterSpacing: 2, marginBottom: 14 }}>
                            🏆 TOP 5 PERFORMERS — Q2 ROI</div>
                        {q2Top5.map((r, i) => (
                        <div key={r.code} style={{ display: "flex" , justifyContent: "space-between" ,
                            alignItems: "center" , padding: "10px 0" , borderBottom: i < q2Top5.length - 1 ? `1px solid ${BORDER}`
                            : "none" }}>
                            <div style={{ display: "flex" , gap: 10, alignItems: "center" }}>
                                <div style={{ width: 26, height: 26, borderRadius: "50%" , background: POS,
                                    color: "#000" , fontWeight: 800, fontSize: 12, display: "flex" ,
                                    alignItems: "center" , justifyContent: "center" }}>{i + 1}</div>
                                <div>
                                    <div style={{ fontWeight: 700, fontSize: 15, color: "var(--text)" }}>{r.name}</div>
                                    <div style={{ color: MUTED2_C , fontSize: 11 }}>{r.strategy || "—"} · {fmtFund(r.fund)}
                                    </div>
                                </div>
                            </div>
                            <div style={{ textAlign: "right" }}>
                                <div style={{ color: POS, fontWeight: 800, fontFamily: "'DM Mono', monospace" ,
                                    fontSize: 14 }}>{fmtROI(r.q2_roi)}</div>
                                <div style={{ color: MUTED_C , fontSize: 11 }}>{fmtSign(r.q2)}</div>
                            </div>
                        </div>
                        ))}
                    </div>

                    {/* Q2 Bot 5 */}
                    <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                        <div style={{ color: NEG, fontSize: 12, fontWeight: 800, letterSpacing: 2, marginBottom: 14 }}>
                            ⚠️ BOTTOM 5 PERFORMERS — Q2 ROI</div>
                        {q2Bot5.map((r, i) => (
                        <div key={r.code} style={{ display: "flex" , justifyContent: "space-between" ,
                            alignItems: "center" , padding: "10px 0" , borderBottom: i < q2Bot5.length - 1 ? `1px solid ${BORDER}`
                            : "none" }}>
                            <div style={{ display: "flex" , gap: 10, alignItems: "center" }}>
                                <div style={{ width: 26, height: 26, borderRadius: "50%" , background: NEG,
                                    color: "#fff" , fontWeight: 800, fontSize: 12, display: "flex" ,
                                    alignItems: "center" , justifyContent: "center" }}>{i + 1}</div>
                                <div>
                                    <div style={{ fontWeight: 700, fontSize: 15, color: "var(--text)" }}>{r.name}</div>
                                    <div style={{ color: MUTED2_C , fontSize: 11 }}>{r.strategy || "—"} · {fmtFund(r.fund)}
                                    </div>
                                </div>
                            </div>
                            <div style={{ textAlign: "right" }}>
                                <div style={{ color: NEG, fontWeight: 800, fontFamily: "'DM Mono', monospace" ,
                                    fontSize: 14 }}>{fmtROI(r.q2_roi)}</div>
                                <div style={{ color: MUTED_C , fontSize: 11 }}>{fmt(r.q2)}</div>
                            </div>
                        </div>
                        ))}
                    </div>
                </div>
                )}

                {/* Best vs Worst — Q3 */}
                {sectionHead("Q3 Best / Worst Performers (Oct + Nov + Dec)")}
                {q3Ranked.length === 0 ? (
                    <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}`,
                        color: MUTED_C, fontSize: 13, marginBottom: 28 }}>
                        No Q3 trades booked yet — this will populate as October / November / December data is entered.
                    </div>
                ) : (
                <div style={{ display: "grid" , gridTemplateColumns: "1fr 1fr" , gap: 24, marginBottom: 28 }}>
                    {/* Q3 Top 5 */}
                    <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                        <div style={{ color: POS, fontSize: 12, fontWeight: 800, letterSpacing: 2, marginBottom: 14 }}>
                            🏆 TOP 5 PERFORMERS — Q3 ROI</div>
                        {q3Top5.map((r, i) => (
                        <div key={r.code} style={{ display: "flex" , justifyContent: "space-between" ,
                            alignItems: "center" , padding: "10px 0" , borderBottom: i < q3Top5.length - 1 ? `1px solid ${BORDER}`
                            : "none" }}>
                            <div style={{ display: "flex" , gap: 10, alignItems: "center" }}>
                                <div style={{ width: 26, height: 26, borderRadius: "50%" , background: POS,
                                    color: "#000" , fontWeight: 800, fontSize: 12, display: "flex" ,
                                    alignItems: "center" , justifyContent: "center" }}>{i + 1}</div>
                                <div>
                                    <div style={{ fontWeight: 700, fontSize: 15, color: "var(--text)" }}>{r.name}</div>
                                    <div style={{ color: MUTED2_C , fontSize: 11 }}>{r.strategy || "—"} · {fmtFund(r.fund)}
                                    </div>
                                </div>
                            </div>
                            <div style={{ textAlign: "right" }}>
                                <div style={{ color: POS, fontWeight: 800, fontFamily: "'DM Mono', monospace" ,
                                    fontSize: 14 }}>{fmtROI(r.q3_roi)}</div>
                                <div style={{ color: MUTED_C , fontSize: 11 }}>{fmtSign(r.q3)}</div>
                            </div>
                        </div>
                        ))}
                    </div>

                    {/* Q3 Bot 5 */}
                    <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                        <div style={{ color: NEG, fontSize: 12, fontWeight: 800, letterSpacing: 2, marginBottom: 14 }}>
                            ⚠️ BOTTOM 5 PERFORMERS — Q3 ROI</div>
                        {q3Bot5.map((r, i) => (
                        <div key={r.code} style={{ display: "flex" , justifyContent: "space-between" ,
                            alignItems: "center" , padding: "10px 0" , borderBottom: i < q3Bot5.length - 1 ? `1px solid ${BORDER}`
                            : "none" }}>
                            <div style={{ display: "flex" , gap: 10, alignItems: "center" }}>
                                <div style={{ width: 26, height: 26, borderRadius: "50%" , background: NEG,
                                    color: "#fff" , fontWeight: 800, fontSize: 12, display: "flex" ,
                                    alignItems: "center" , justifyContent: "center" }}>{i + 1}</div>
                                <div>
                                    <div style={{ fontWeight: 700, fontSize: 15, color: "var(--text)" }}>{r.name}</div>
                                    <div style={{ color: MUTED2_C , fontSize: 11 }}>{r.strategy || "—"} · {fmtFund(r.fund)}
                                    </div>
                                </div>
                            </div>
                            <div style={{ textAlign: "right" }}>
                                <div style={{ color: NEG, fontWeight: 800, fontFamily: "'DM Mono', monospace" ,
                                    fontSize: 14 }}>{fmtROI(r.q3_roi)}</div>
                                <div style={{ color: MUTED_C , fontSize: 11 }}>{fmt(r.q3)}</div>
                            </div>
                        </div>
                        ))}
                    </div>
                </div>
                )}

                {/* Best vs Worst — Q4 */}
                {sectionHead("Q4 Best / Worst Performers (Jan + Feb + Mar)")}
                {q4Ranked.length === 0 ? (
                    <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}`,
                        color: MUTED_C, fontSize: 13, marginBottom: 28 }}>
                        No Q4 trades booked yet — this will populate as January / February / March data is entered.
                    </div>
                ) : (
                <div style={{ display: "grid" , gridTemplateColumns: "1fr 1fr" , gap: 24, marginBottom: 28 }}>
                    {/* Q4 Top 5 */}
                    <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                        <div style={{ color: POS, fontSize: 12, fontWeight: 800, letterSpacing: 2, marginBottom: 14 }}>
                            🏆 TOP 5 PERFORMERS — Q4 ROI</div>
                        {q4Top5.map((r, i) => (
                        <div key={r.code} style={{ display: "flex" , justifyContent: "space-between" ,
                            alignItems: "center" , padding: "10px 0" , borderBottom: i < q4Top5.length - 1 ? `1px solid ${BORDER}`
                            : "none" }}>
                            <div style={{ display: "flex" , gap: 10, alignItems: "center" }}>
                                <div style={{ width: 26, height: 26, borderRadius: "50%" , background: POS,
                                    color: "#000" , fontWeight: 800, fontSize: 12, display: "flex" ,
                                    alignItems: "center" , justifyContent: "center" }}>{i + 1}</div>
                                <div>
                                    <div style={{ fontWeight: 700, fontSize: 15, color: "var(--text)" }}>{r.name}</div>
                                    <div style={{ color: MUTED2_C , fontSize: 11 }}>{r.strategy || "—"} · {fmtFund(r.fund)}
                                    </div>
                                </div>
                            </div>
                            <div style={{ textAlign: "right" }}>
                                <div style={{ color: POS, fontWeight: 800, fontFamily: "'DM Mono', monospace" ,
                                    fontSize: 14 }}>{fmtROI(r.q4_roi)}</div>
                                <div style={{ color: MUTED_C , fontSize: 11 }}>{fmtSign(r.q4)}</div>
                            </div>
                        </div>
                        ))}
                    </div>

                    {/* Q4 Bot 5 */}
                    <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                        <div style={{ color: NEG, fontSize: 12, fontWeight: 800, letterSpacing: 2, marginBottom: 14 }}>
                            ⚠️ BOTTOM 5 PERFORMERS — Q4 ROI</div>
                        {q4Bot5.map((r, i) => (
                        <div key={r.code} style={{ display: "flex" , justifyContent: "space-between" ,
                            alignItems: "center" , padding: "10px 0" , borderBottom: i < q4Bot5.length - 1 ? `1px solid ${BORDER}`
                            : "none" }}>
                            <div style={{ display: "flex" , gap: 10, alignItems: "center" }}>
                                <div style={{ width: 26, height: 26, borderRadius: "50%" , background: NEG,
                                    color: "#fff" , fontWeight: 800, fontSize: 12, display: "flex" ,
                                    alignItems: "center" , justifyContent: "center" }}>{i + 1}</div>
                                <div>
                                    <div style={{ fontWeight: 700, fontSize: 15, color: "var(--text)" }}>{r.name}</div>
                                    <div style={{ color: MUTED2_C , fontSize: 11 }}>{r.strategy || "—"} · {fmtFund(r.fund)}
                                    </div>
                                </div>
                            </div>
                            <div style={{ textAlign: "right" }}>
                                <div style={{ color: NEG, fontWeight: 800, fontFamily: "'DM Mono', monospace" ,
                                    fontSize: 14 }}>{fmtROI(r.q4_roi)}</div>
                                <div style={{ color: MUTED_C , fontSize: 11 }}>{fmt(r.q4)}</div>
                            </div>
                        </div>
                        ))}
                    </div>
                </div>
                )}

                {/* Full Q1 bar */}
                {sectionHead("Full Q1 P&L & ROI — Best to Worst (F&O Only)")}
                <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                    <ResponsiveContainer width="100%" height={Math.max(500, ranked.length * 22)}>
                        <BarChart data={ranked.map(r=> ({ name: r.name,
                            pnl: r.q1, roi: +(r.q1_roi * 100).toFixed(2), fund: r.fund, fullName: r.name }))}
                            layout="vertical" barSize={14} margin={{ left: 165 }}>
                            <CartesianGrid strokeDasharray="3 3" stroke={BORDER} horizontal={false} />
                            <XAxis type="number" tick={{ fill: MUTED_C , fontSize: 11 }} tickFormatter={v=> fmt(v)}
                                axisLine={false} tickLine={false} />
                                <YAxis type="category" dataKey="name" tick={{ fill: AXIS_C , fontSize: 12 }}
                                    interval={0} width={165} axisLine={false} tickLine={false} />
                                <Tooltip content={({ active, payload })=> {
                                    if (!active || !payload?.length) return null;
                                    const d = payload[0]?.payload;
                                    return (
                                    <div style={{ background: TIP_BG , border: `1px solid ${TIP_BORDER}`, borderRadius:
                                        8, padding: "10px 14px" , fontSize: 12 }}>
                                        <div style={{ color: ACCENT, fontWeight: 700 }}>{d?.fullName}</div>
                                        <div style={{ color: d?.pnl>= 0 ? POS : NEG }}>Q1 P&L: {fmt(d?.pnl)}</div>
                                        <div style={{ color: d?.roi>= 0 ? POS : NEG }}>Q1 ROI: {d?.roi?.toFixed(2)}%
                                        </div>
                                    </div>
                                    );
                                    }} />
                                    <ReferenceLine x={0} stroke={BORDER} />
                                    <Bar dataKey="pnl" name="Q1 P&L" radius={[0, 4, 4, 0]}>
                                        {ranked.map((d, i) => <Cell key={i} fill={d.q1>= 0 ? POS : NEG} />)}
                                    </Bar>
                        </BarChart>
                    </ResponsiveContainer>
                </div>

                <div style={{ height: 40 }} />

                {sectionHead("Q1 2026–27 Consolidated Cash & ETF Report")}

                {/* Full Cash Q1 Bar Chart */}
                {sectionHead("Full Q1 P&L & ROI — Best to Worst (Cash & ETF Only)")}
                <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                    <ResponsiveContainer width="100%" height={Math.max(250, cashRanked.length * 35)}>
                        <BarChart data={cashRanked.map(r=> ({ name: r.name,
                            pnl: r.q1, roi: +(r.q1_roi * 100).toFixed(2), fund: r.fund, fullName: r.name, strategy: r.strategy }))}
                            layout="vertical" barSize={16} margin={{ left: 165 }}>
                            <CartesianGrid strokeDasharray="3 3" stroke={BORDER} horizontal={false} />
                            <XAxis type="number" tick={{ fill: MUTED_C , fontSize: 11 }} tickFormatter={v=> fmt(v)}
                                axisLine={false} tickLine={false} />
                            <YAxis type="category" dataKey="name" tick={{ fill: AXIS_C , fontSize: 12 }}
                                interval={0} width={165} axisLine={false} tickLine={false} />
                            <Tooltip content={({ active, payload })=> {
                                if (!active || !payload?.length) return null;
                                const d = payload[0]?.payload;
                                return (
                                <div style={{ background: TIP_BG , border: `1px solid ${TIP_BORDER}`, borderRadius:
                                    8, padding: "10px 14px" , fontSize: 12 }}>
                                    <div style={{ color: "var(--gold)" , fontWeight: 700 }}>{d?.fullName}</div>
                                    <div style={{ color: MUTED_C , fontSize: 11 }}>{d?.strategy || "—"} ·
                                        ₹{d?.fund}Cr</div>
                                    <div style={{ color: d?.pnl>= 0 ? POS : NEG }}>Q1 P&L: {fmt(d?.pnl)}</div>
                                    <div style={{ color: d?.roi>= 0 ? POS : NEG }}>Q1 ROI: {d?.roi?.toFixed(2)}%
                                    </div>
                                </div>
                                );
                                }} />
                            <ReferenceLine x={0} stroke={BORDER} />
                            <Bar dataKey="pnl" name="Q1 P&L" radius={[0, 4, 4, 0]}>
                                {cashRanked.map((d, i) => <Cell key={i} fill={d.q1>= 0 ? "var(--gold)" : NEG} />)}
                            </Bar>
                        </BarChart>
                    </ResponsiveContainer>
                </div>
            </div>
            )}

            {/* ── USER PERFORMANCE ── */}
            {showSection("user") && (
            <div className="print-section">
                <div className="no-print" style={{ display: "flex", justifyContent: "flex-end", gap: 10, marginBottom: 12 }}>
                    <ExportBtn onClick={exportUserSheet} label="Export User Sheet" />
                    <ExportBtn onClick={exportUserPdf} label="Export User PDF" icon="📄"
                        title="Download this view as a printable PDF report" />
                </div>
                {sectionHead("User-Wise Performance Table")}

                {/* Search — filters the table below and scopes the Export User Sheet button */}
                <div className="no-print" style={{ display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap", marginBottom: 14 }}>
                    <div style={{ position: "relative", flex: "0 1 340px", minWidth: 220 }}>
                        <span style={{ position: "absolute", left: 12, top: "50%", transform: "translateY(-50%)",
                            color: MUTED2_C, fontSize: 13, pointerEvents: "none" }}>&#128269;</span>
                        <input
                            type="text"
                            value={userSearch}
                            onChange={e => setUserSearch(e.target.value)}
                            onKeyDown={e => { if (e.key === "Escape") setUserSearch(""); }}
                            placeholder="Search user by name, code or strategy…"
                            style={{ width: "100%", padding: "9px 34px 9px 34px", borderRadius: 8,
                                border: `1px solid ${BORDER}`, background: "var(--panel)", color: "var(--text)",
                                fontFamily: "'DM Sans', sans-serif", fontSize: 12, outline: "none" }} />
                        {userSearch && (
                        <button onClick={() => setUserSearch("")} title="Clear search"
                            style={{ position: "absolute", right: 8, top: "50%", transform: "translateY(-50%)",
                                background: "none", border: "none", color: MUTED_C, cursor: "pointer",
                                fontSize: 15, lineHeight: 1, padding: 2 }}>&times;</button>
                        )}
                    </div>
                    {/* Period picker — scopes the table, the Excel export and the PDF section */}
                    <div data-period-filter style={{ position: "relative" }}>
                        <button onClick={() => setShowPeriods(v => !v)}
                            style={{ display: "flex", alignItems: "center", gap: 8, padding: "9px 14px", borderRadius: 8,
                                border: `1px solid ${showPeriods || !allPeriodsOn ? ACCENT : BORDER}`,
                                background: "var(--panel)", color: allPeriodsOn ? "var(--text)" : ACCENT,
                                fontFamily: "'DM Sans', sans-serif", fontSize: 12, fontWeight: 700,
                                cursor: "pointer", outline: "none", whiteSpace: "nowrap" }}>
                            <span>&#128197; Periods</span>
                            <span style={{ color: MUTED_C, fontWeight: 500 }}>
                                {allPeriodsOn ? "All" : `${activePeriods.length} of ${PERIODS.length}`}
                            </span>
                            <span style={{ color: MUTED_C, fontSize: 9 }}>&#9660;</span>
                        </button>
                        {showPeriods && (
                        <div style={{ position: "absolute", top: "calc(100% + 8px)", left: 0, zIndex: 60, width: 302,
                            background: CARD, border: `1px solid ${BORDER}`, borderRadius: 12, padding: 14,
                            boxShadow: "0 18px 40px rgba(0,0,0,0.45)" }}>
                            <div style={{ display: "flex", flexWrap: "wrap", gap: 6, marginBottom: 12,
                                paddingBottom: 12, borderBottom: `1px solid ${BORDER}` }}>
                                {[
                                { label: "All", pred: () => true },
                                { label: "Months only", pred: p => p.kind === "month" },
                                { label: "Totals only", pred: p => p.kind !== "month" },
                                { label: "Q1", pred: p => p.q === "q1" },
                                { label: "Q2", pred: p => p.q === "q2" },
                                { label: "Q3", pred: p => p.q === "q3" },
                                { label: "Q4", pred: p => p.q === "q4" },
                                { label: "FY", pred: p => p.key === "year" },
                                ].map(preset => (
                                <button key={preset.label} onClick={() => setPeriods(preset.pred)}
                                    style={{ padding: "5px 10px", borderRadius: 6, fontSize: 10, fontWeight: 700,
                                        border: `1px solid ${BORDER}`, background: "transparent", color: "var(--violet)",
                                        cursor: "pointer", outline: "none", fontFamily: "'DM Sans', sans-serif" }}>
                                    {preset.label}
                                </button>
                                ))}
                            </div>
                            {PERIOD_GROUPS.map(g => (
                            <div key={g.title} style={{ marginBottom: 10 }}>
                                <div style={{ color: MUTED_C, fontSize: 9, fontWeight: 800, letterSpacing: 1.5,
                                    marginBottom: 6, textTransform: "uppercase" }}>{g.title}</div>
                                <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
                                    {g.keys.map(k => {
                                    const p = PERIODS.find(x => x.key === k);
                                    const on = periodSel[k];
                                    return (
                                    <button key={k} onClick={() => togglePeriod(k)}
                                        style={{ padding: "6px 11px", borderRadius: 999, fontSize: 11, fontWeight: 700,
                                            border: `1px solid ${on ? ACCENT : BORDER}`,
                                            background: on ? "var(--row-alt)" : "transparent",
                                            color: on ? ACCENT : MUTED_C, cursor: "pointer", outline: "none",
                                            fontFamily: "'DM Sans', sans-serif" }}>{p.full}</button>
                                    );
                                    })}
                                </div>
                            </div>
                            ))}
                        </div>
                        )}
                    </div>
                    <span style={{ color: MUTED_C, fontSize: 11, fontWeight: 700, letterSpacing: 1 }}>
                        {userSearch.trim()
                            ? `${userFiltered.length} of ${ranked.length} ACCOUNTS · EXPORT COVERS THE MATCH`
                            : `${ranked.length} ACCOUNTS`}
                    </span>
                </div>

                {/* Quarter group toggles — show/hide a whole quarter's columns at once */}
                <div className="no-print" style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap",
                    marginBottom: 14 }}>
                    <span style={{ color: MUTED_C, fontSize: 10, fontWeight: 800, letterSpacing: 1.5,
                        textTransform: "uppercase", marginRight: 2 }}>Quarter groups</span>
                    {PERIOD_GROUPS.map(g => {
                    const st = groupState(g);
                    const on = st === "on", mixed = st === "mixed";
                    return (
                    <button key={g.id} onClick={() => toggleGroup(g)}
                        title={on ? `Hide ${g.short} (${g.span})` : `Show ${g.short} (${g.span})`}
                        style={{ display: "flex", alignItems: "center", gap: 7, padding: "7px 13px", borderRadius: 999,
                            border: `1px solid ${on || mixed ? ACCENT : BORDER}`,
                            background: on ? "var(--row-alt)" : "transparent",
                            color: on || mixed ? ACCENT : MUTED_C, cursor: "pointer", outline: "none",
                            fontFamily: "'DM Sans', sans-serif", fontSize: 11, fontWeight: 700 }}>
                        <span style={{ width: 9, height: 9, borderRadius: 3, flexShrink: 0,
                            border: `1px solid ${on || mixed ? ACCENT : MUTED_C}`,
                            background: on ? ACCENT : mixed ? `${ACCENT}66` : "transparent" }} />
                        <span>{g.short}</span>
                        <span style={{ color: MUTED_C, fontWeight: 500 }}>{g.span}</span>
                    </button>
                    );
                    })}
                </div>

            <div style={{ background: CARD, borderRadius: 12, border: `1px solid ${BORDER}`, overflow: "auto" }}>
                    <table style={{ width: "100%" , borderCollapse: "collapse" , fontSize: 11 }}>
                        <thead>
                            {/* Quarter band: one merged cell over each quarter's visible columns.
                                Clicking it collapses that quarter out of the table. */}
                            {periodSpans.length > 0 && (
                            <tr style={{ background: "var(--panel)" }}>
                                <th colSpan={5} style={{ borderBottom: `1px solid ${BORDER}` }} />
                                {periodSpans.map((s, i) => (
                                <th key={s.group.id} colSpan={s.count * 2}
                                    onClick={() => setGroup(s.group, false)}
                                    title={`Hide ${s.group.short} (${s.group.span})`}
                                    style={{ padding: "7px 10px", textAlign: "center", whiteSpace: "nowrap",
                                        cursor: "pointer", userSelect: "none", color: ACCENT,
                                        fontSize: 10, fontWeight: 800, letterSpacing: 1.5, textTransform: "uppercase",
                                        background: i % 2 === 0 ? "transparent" : "var(--row-alt)",
                                        borderBottom: `1px solid ${BORDER}`,
                                        borderLeft: `1px solid ${BORDER}` }}>
                                    {s.group.short} · {s.group.span}
                                </th>
                                ))}
                            </tr>
                            )}
                            <tr style={{ background: "var(--panel)" , borderBottom: `1px solid ${BORDER}` }}>
                                {["#", "Code", "Name", "Strategy", "Fund (Cr)"]
                                  .concat(activePeriods.flatMap(p => [`${p.label} P&L`, `${p.label} ROI`])).map(h => (
                                <th key={h} style={{ padding: "11px 10px" , textAlign: "left" , color: "var(--muted)" ,
                                    fontWeight: 700, letterSpacing: 1, whiteSpace: "nowrap" }}>{h}</th>
                                ))}
                            </tr>
                        </thead>
                        <tbody>
                            {userFiltered.length === 0 && (
                            <tr><td colSpan={5 + activePeriods.length * 2} style={{ padding: "22px 10px", textAlign: "center", color: MUTED_C }}>
                                No accounts match “{userSearch.trim()}”.
                            </td></tr>
                            )}
                            {userFiltered.length > 0 && activePeriods.length === 0 && (
                            <tr><td colSpan={5} style={{ padding: "22px 10px", textAlign: "center", color: MUTED_C }}>
                                No periods selected — pick a month or quarter in the Periods filter.
                            </td></tr>
                            )}
                            {userFiltered.map((r, i) => {
                            const rowBg = i % 2 === 0 ? CARD : "var(--row-alt)";
                            return (
                            <tr key={r.code} style={{ background: rowBg, borderBottom: `1px solid ${BORDER}22` }}>
                                <td style={{ padding: "9px 10px" , color: "var(--muted2)" }}>{userRank.get(r.code) || i + 1}</td>
                                <td style={{ padding: "9px 10px" , color: ACCENT, fontFamily: "'DM Mono', monospace" ,
                                    fontSize: 11 }}>{r.code}</td>
                                <td style={{ padding: "9px 10px" , fontWeight: 700, color: "var(--text)", whiteSpace: "nowrap" }}>{r.name}</td>
                                <td style={{ padding: "9px 10px" , color: "var(--muted)" , fontSize: 11 }}>{r.strategy || "—"}
                                </td>
                                <td style={{ padding: "9px 10px" , fontFamily: "'DM Mono', monospace" , color: "var(--axis)" }}>
                                    {r.fund}</td>
                                {activePeriods.map(p => [r[p.key], r[p.key + "_roi"]]).map(([pnl, roi], j) => (
                                <>
                                    <td key={`pnl${j}`} style={{ padding: "9px 10px" , fontFamily: "'DM Mono', monospace" ,
                                        color: pnl>= 0 ? POS : NEG, whiteSpace: "nowrap", fontWeight: pnl !== 0 ? 700 : 400 }}>{pnl === 0 ? "—" :
                                        fmtSign(pnl)}</td>
                                    <td key={`roi${j}`} style={{ padding: "9px 10px" , fontFamily: "'DM Mono', monospace" ,
                                        color: roi>= 0 ? POS : NEG, fontWeight: roi !== 0 ? 700 : 400 }}>{roi === 0 ? "—" : fmtROI(roi)}</td>
                                </>
                                ))}
                            </tr>
                            );
                            })}
                        </tbody>
                    </table>
                </div>
            </div>
            )}

            {/* ── STRATEGY ── */}
            {showSection("strategy") && (
            <div className="print-section">
                <div className="no-print" style={{ display: "flex", justifyContent: "flex-end", marginBottom: 12 }}>
                    <ExportBtn onClick={exportStrategySheet} label="Export Strategy Sheet" />
                </div>
                {sectionHead("Strategy-Wise Q1 Performance")}
                <div style={{ display: "grid" , gridTemplateColumns: "1fr 1fr" , gap: 24, marginBottom: 28 }}>
                    <div id="rpt-strategy-pnl" style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                        <div style={{ color: MUTED_C , fontSize: 12, fontWeight: 700, marginBottom: 14 }}>STRATEGY NET
                            P&L — Q1</div>
                        <ResponsiveContainer width="100%" height={320}>
                            <BarChart data={strategyData.slice(0, 14)} layout="vertical" barSize={18} margin={{ left: 120
                                }}>
                                <CartesianGrid strokeDasharray="3 3" stroke={BORDER} horizontal={false} />
                                <XAxis type="number" tick={{ fill: MUTED_C , fontSize: 11 }} tickFormatter={v=>
                                    fmt(v)} axisLine={false} tickLine={false} />
                                    <YAxis type="category" dataKey="strategy" tick={{ fill: AXIS_C , fontSize: 12 }}
                                        interval={0} width={120} axisLine={false} tickLine={false} />
                                    <Tooltip content={<CustomTooltip />} />
                                    <ReferenceLine x={0} stroke={BORDER} />
                                    <Bar dataKey="pnl" name="Q1 P&L" radius={[0, 4, 4, 0]}>
                                        {strategyData.slice(0, 14).map((d, i) => <Cell key={i} fill={d.pnl>= 0 ? POS :
                                            NEG} />)}
                                    </Bar>
                            </BarChart>
                        </ResponsiveContainer>
                    </div>

                    <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                        <div style={{ color: MUTED_C , fontSize: 12, fontWeight: 700, marginBottom: 14 }}>STRATEGY ROI
                            % — Q1</div>
                        <ResponsiveContainer width="100%" height={320}>
                            <BarChart data={strategyData.filter(d=> d.fund > 0).slice(0, 14)} layout="vertical"
                                barSize={18} margin={{ left: 120 }}>
                                <CartesianGrid strokeDasharray="3 3" stroke={BORDER} horizontal={false} />
                                <XAxis type="number" tick={{ fill: MUTED_C , fontSize: 11 }} tickFormatter={v=>
                                    `${v}%`} axisLine={false} tickLine={false} />
                                    <YAxis type="category" dataKey="strategy" tick={{ fill: AXIS_C , fontSize: 12 }}
                                        interval={0} width={120} axisLine={false} tickLine={false} />
                                    <Tooltip content={<CustomTooltip />} />
                                    <ReferenceLine x={0} stroke={BORDER} />
                                    <Bar dataKey="roi" name="ROI %" radius={[0, 4, 4, 0]}>
                                        {strategyData.filter(d => d.fund > 0).slice(0, 14).map((d, i) => <Cell key={i}
                                            fill={d.roi>= 0 ? POS : NEG} />)}
                                    </Bar>
                            </BarChart>
                        </ResponsiveContainer>
                    </div>
                </div>

                {/* Strategy table */}
                <div style={{ background: CARD, borderRadius: 12, border: `1px solid ${BORDER}`, overflow: "auto" }}>
                    <table style={{ width: "100%" , borderCollapse: "collapse" , fontSize: 11 }}>
                        <thead>
                            <tr style={{ background: "var(--panel)" , borderBottom: `1px solid ${BORDER}` }}>
                                {["Strategy", "Accounts", "Fund (Cr)", "Q1 Net P&L", "Q1 ROI", "Status"].map(h => (
                                <th key={h} style={{ padding: "11px 14px" , textAlign: "left" , color: "var(--muted)" ,
                                    fontWeight: 700, letterSpacing: 1 }}>{h}</th>
                                ))}
                            </tr>
                        </thead>
                        <tbody>
                            {strategyData.map((s, i) => (
                            <tr key={s.strategy} style={{ background: i % 2===0 ? CARD : "var(--row-alt)" , borderBottom: `1px
                                solid ${BORDER}22` }}>
                                <td style={{ padding: "9px 14px" , fontWeight: 700, color: "var(--text)" }}>{s.strategy}</td>
                                <td style={{ padding: "9px 14px" , color: "var(--muted)" }}>{s.count}</td>
                                <td style={{ padding: "9px 14px" , fontFamily: "'DM Mono', monospace" ,
                                    color: "var(--axis)" }}>₹{s.fund.toFixed(1)}</td>
                                <td style={{ padding: "9px 14px" , fontFamily: "'DM Mono', monospace" , color: s.pnl>=
                                    0 ? POS : NEG, fontWeight: 700 }}>{fmtSign(s.pnl)}</td>
                                <td style={{ padding: "9px 14px" , fontFamily: "'DM Mono', monospace" , color: s.roi>=
                                    0 ? POS : NEG, fontWeight: 700 }}>{s.fund > 0 ? `${s.roi.toFixed(2)}%` : "—"}</td>
                                <td style={{ padding: "9px 14px" }}>
                                    <span style={{ background: s.pnl>= 0 ? "rgba(34,197,94,0.15)" :
                                        "rgba(244,63,94,0.15)", color: s.pnl >= 0 ? POS : NEG, padding: "3px 10px",
                                        borderRadius: 20, fontSize: 11, fontWeight: 700 }}>
                                        {s.pnl >= 0 ? "PROFIT" : "LOSS"}
                                    </span>
                                </td>
                            </tr>
                            ))}
                        </tbody>
                    </table>
                </div>
            </div>
            )}


            {/* ── CASH / ETF / ATS ── */}
            {showSection("cash") && (() => {
            // Same population as the charts and detail table below. This used to
            // read `group === 2` (the Deepesh group), which has no Jul–Sep data
            // and is not the Cash/ETF set at all.
            const cashSection = DATA_CASH;
            const cashTotalFund = cashSection.reduce((s, r) => s + r.fund, 0);
            const cashByMonth = monthAgg(cashSection, cashTotalFund);
            const cashQ1 = QUARTERS[0].months.reduce((s, k) => s + cashByMonth[k].pnl, 0);
            const cashQ2 = QUARTERS[1].months.reduce((s, k) => s + cashByMonth[k].pnl, 0);
            const cashQ3 = QUARTERS[2].months.reduce((s, k) => s + cashByMonth[k].pnl, 0);
            const cashQ4 = QUARTERS[3].months.reduce((s, k) => s + cashByMonth[k].pnl, 0);
            const cashFY = cashQ1 + cashQ2 + cashQ3 + cashQ4;
            const cashROI = (v) => cashTotalFund > 0 ? v / (cashTotalFund * 1e7) : 0;
            const cashMonth = latestMonth(cashByMonth);
            const cashDetail = buildQuarterDetail(openCashQuarter, cashByMonth, cashTotalFund);
            const cashDropdown = cashDetail
              ? <QuarterMonths detail={cashDetail} totalFund={cashTotalFund} />
              : null;
            const cashTrend = FY_MONTHS.map(m => ({
              month: m.label, pnl: cashByMonth[m.key].pnl, roi: cashByMonth[m.key].roi,
            }));
            return (
            <div className="print-section">
                <div className="no-print" style={{ display: "flex", justifyContent: "flex-end", marginBottom: 12 }}>
                    <ExportBtn onClick={exportCashSheet} label="Export Cash / ETF Sheet" />
                </div>
                {/* Notice banner */}
                <div style={{ background: "rgba(234,179,8,0.08)" , border: "1px solid rgba(234,179,8,0.3)" ,
                    borderRadius: 10, padding: "12px 18px" , marginBottom: 24, display: "flex" , alignItems: "center" ,
                    gap: 10 }}>
                    <span style={{ fontSize: 18 }}>💰</span>
                    <span style={{ color: "#fbbf24" , fontSize: 13 }}>
                        Cash / ETF / ATS accounts are broken out <strong>separately</strong> here and kept out of the
                        F&O tables and charts so they don't skew strategy numbers. They <strong>are</strong> counted in
                        the dashboard's headline totals (Total AUM and Q1 / Q2 / FY P&L).
                    </span>
                </div>

                {/* KPIs */}
                <div style={{ display: "grid" , gridTemplateColumns: "repeat(auto-fit, minmax(150px, 1fr))" , gap: 12,
                    marginBottom: 24 }}>
                    <StatCard label="Cash AUM" value={fmtFund(cashTotalFund)}
                        sub={`${cashSection.length} accounts`} color="#fbbf24" />
                    <StatCard label="Q1 Net P&L" value={fmtSign(cashQ1)} sub={`ROI ${fmtROI(cashROI(cashQ1))} · Apr–Jun`}
                        color={cashQ1>= 0 ? POS : NEG}
                        onClick={printMode ? undefined : () => toggleCashQuarter("q1")} hint="Monthly split"
                        open={openCashQuarter === "q1"} dropdown={cashDropdown} />
                    <StatCard label="Q2 Net P&L" value={fmtSign(cashQ2)} sub={`ROI ${fmtROI(cashROI(cashQ2))} · Jul–Sep`}
                        color={cashQ2>= 0 ? POS : NEG}
                        onClick={printMode ? undefined : () => toggleCashQuarter("q2")} hint="Monthly split"
                        open={openCashQuarter === "q2"} dropdown={cashDropdown} />
                    <StatCard label="Q3 Net P&L" value={fmtSign(cashQ3)} sub={`ROI ${fmtROI(cashROI(cashQ3))} · Oct–Dec`}
                        color={cashQ3>= 0 ? POS : NEG}
                        onClick={printMode ? undefined : () => toggleCashQuarter("q3")} hint="Monthly split"
                        open={openCashQuarter === "q3"} dropdown={cashDropdown} />
                    <StatCard label="Q4 Net P&L" value={fmtSign(cashQ4)} sub={`ROI ${fmtROI(cashROI(cashQ4))} · Jan–Mar`}
                        color={cashQ4>= 0 ? POS : NEG}
                        onClick={printMode ? undefined : () => toggleCashQuarter("q4")} hint="Monthly split"
                        open={openCashQuarter === "q4"} dropdown={cashDropdown} />
                    <StatCard label="FY Net P&L (YTD)" value={fmtSign(cashFY)} sub={`ROI ${fmtROI(cashROI(cashFY))} · Q1 + Q2 + Q3 + Q4`}
                        color={cashFY>= 0 ? POS : NEG}
                        onClick={printMode ? undefined : () => toggleCashQuarter("fy")} hint="All months"
                        open={openCashQuarter === "fy"} dropdown={cashDropdown} />
                    <StatCard label={`${cashMonth.label} P&L`} value={fmtSign(cashByMonth[cashMonth.key].pnl)}
                        sub={`ROI ${fmtROI(cashByMonth[cashMonth.key].roi)} · Current month`}
                        color={cashByMonth[cashMonth.key].pnl >= 0 ? POS : NEG} />
                    {/* Browser print can't open dropdowns — lay the months out flat. */}
                    {printMode && FY_MONTHS.map(m => (
                    <StatCard key={m.key} label={`${m.label} P&L`} value={fmtSign(cashByMonth[m.key].pnl)}
                        sub={fmtROI(cashByMonth[m.key].roi)}
                        color={cashByMonth[m.key].pnl >= 0 ? POS : NEG} />
                    ))}
                </div>

                {/* Trend charts */}
                {sectionHead("Cash / ETF Monthly Trend")}
                <div style={{ display: "grid" , gridTemplateColumns: "1fr 1fr" , gap: 24, marginBottom: 28 }}>
                    <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                        <div style={{ color: MUTED_C , fontSize: 12, fontWeight: 700, marginBottom: 14 }}>MONTHLY NET
                            P&L (₹)</div>
                        <ResponsiveContainer width="100%" height={200}>
                            <BarChart data={cashTrend} barSize={50}>
                                <CartesianGrid strokeDasharray="3 3" stroke={BORDER} />
                                <XAxis dataKey="month" tick={{ fill: MUTED_C , fontSize: 12 }} axisLine={false}
                                    tickLine={false} />
                                <YAxis tick={{ fill: MUTED_C , fontSize: 11 }} tickFormatter={v=> fmt(v)}
                                    axisLine={false} tickLine={false} />
                                    <Tooltip content={<CustomTooltip />} />
                                    <ReferenceLine y={0} stroke={BORDER} />
                                    <Bar dataKey="pnl" name="Net P&L" radius={[6,6,0,0]}>
                                        {cashTrend.map((d, i) => <Cell key={i} fill={d.pnl>= 0 ? "#fbbf24" : NEG} />)}
                                    </Bar>
                            </BarChart>
                        </ResponsiveContainer>
                    </div>
                    <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}` }}>
                        <div style={{ color: MUTED_C , fontSize: 12, fontWeight: 700, marginBottom: 14 }}>MONTHLY ROI
                            (%)</div>
                        <ResponsiveContainer width="100%" height={200}>
                            <LineChart data={cashTrend}>
                                <CartesianGrid strokeDasharray="3 3" stroke={BORDER} />
                                <XAxis dataKey="month" tick={{ fill: MUTED_C , fontSize: 12 }} axisLine={false}
                                    tickLine={false} />
                                <YAxis tick={{ fill: MUTED_C , fontSize: 11 }} tickFormatter={v=> `${(v*100).toFixed(2)}%`}
                                    axisLine={false} tickLine={false} />
                                    <Tooltip content={<CustomTooltip />} />
                                    <ReferenceLine y={0} stroke={BORDER} />
                                    <Line dataKey="roi" name="ROI %" stroke="#fbbf24" strokeWidth={3} dot={{
                                        fill: "#fbbf24" , r: 6 }} />
                            </LineChart>
                        </ResponsiveContainer>
                    </div>
                </div>

                {/* Full-year bar chart */}
                {sectionHead("Cash / ETF — Best to Worst (FY YTD)")}
                <div style={{ background: CARD, borderRadius: 12, padding: 20, border: `1px solid ${BORDER}`,
                    marginBottom: 28 }}>
                    <ResponsiveContainer width="100%" height={Math.max(200, cashRankedFY.length * 38)}>
                        <BarChart data={cashRankedFY.map(r=> ({ name: r.name, pnl: r.year, roi: +(r.year_roi*100).toFixed(2), fund: r.fund, fullName: r.name,
                            strategy: r.strategy }))} layout="vertical" barSize={20} margin={{ left: 165 }}>
                            <CartesianGrid strokeDasharray="3 3" stroke={BORDER} horizontal={false} />
                            <XAxis type="number" tick={{ fill: MUTED_C , fontSize: 11 }} tickFormatter={v=> fmt(v)}
                                axisLine={false} tickLine={false} />
                                <YAxis type="category" dataKey="name" tick={{ fill: AXIS_C , fontSize: 12 }}
                                    interval={0} width={165} axisLine={false} tickLine={false} />
                                <Tooltip content={({ active, payload })=> {
                                    if (!active || !payload?.length) return null;
                                    const d = payload[0]?.payload;
                                    return (
                                    <div style={{ background: TIP_BG , border: `1px solid ${TIP_BORDER}`, borderRadius:
                                        8, padding: "10px 14px" , fontSize: 12 }}>
                                        <div style={{ color: "var(--gold)" , fontWeight: 700 }}>{d?.fullName}</div>
                                        <div style={{ color: MUTED_C , fontSize: 11 }}>{d?.strategy || "—"} ·
                                            ₹{d?.fund}Cr</div>
                                        <div style={{ color: d?.pnl>= 0 ? POS : NEG }}>FY P&L: {fmt(d?.pnl)}</div>
                                        <div style={{ color: d?.roi>= 0 ? POS : NEG }}>FY ROI: {d?.roi?.toFixed(2)}%
                                        </div>
                                    </div>
                                    );
                                    }} />
                                    <ReferenceLine x={0} stroke={BORDER} />
                                    <Bar dataKey="pnl" name="FY P&L" radius={[0,4,4,0]}>
                                        {cashRankedFY.map((d, i) => <Cell key={i} fill={d.year>= 0 ? "#fbbf24" : NEG} />)}
                                    </Bar>
                        </BarChart>
                    </ResponsiveContainer>
                </div>

                {/* Detail table */}
                {sectionHead("Cash / ETF Account Detail")}
                <div style={{ background: CARD, borderRadius: 12, border: `1px solid ${BORDER}`, overflow: "auto" }}>
                    <table style={{ width: "100%" , borderCollapse: "collapse" , fontSize: 11 }}>
                        <thead>
                            <tr style={{ background: "var(--panel)" , borderBottom: `1px solid ${BORDER}` }}>
                                {["#","Code","Name","Strategy","Fund (Cr)","Apr P&L","May P&L","Jun P&L","Q1 P&L","Q1 ROI",
                                  "Jul P&L","Aug P&L","Sep P&L","Q2 P&L","Q2 ROI","FY P&L","FY ROI"].map(h => (
                                <th key={h} style={{ padding:"11px 10px", textAlign:"left", color:"var(--muted)",
                                    fontWeight:700, letterSpacing:1, whiteSpace:"nowrap" }}>{h}</th>
                                ))}
                            </tr>
                        </thead>
                        <tbody>
                            {cashRanked.map((r, i) => (
                            <tr key={r.code} style={{ background: i % 2===0 ? CARD : "var(--row-alt)" , borderBottom: `1px
                                solid ${BORDER}22` }}>
                                <td style={{ padding:"9px 10px", color:"var(--muted2)" }}>{i+1}</td>
                                <td style={{ padding:"9px 10px", color:"var(--gold)", fontFamily:"'DM Mono',monospace",
                                    fontSize:11 }}>{r.code}</td>
                                <td style={{ padding:"9px 10px", fontWeight:700, color:"var(--text)" }}>{r.name}</td>
                                <td style={{ padding:"9px 10px", color:"var(--muted)", fontSize:11 }}>{r.strategy || "—"}</td>
                                <td style={{ padding:"9px 10px", fontFamily:"'DM Mono',monospace", color:"var(--axis)" }}>
                                    {r.fund}</td>
                                {[r.apr, r.may, r.jun, r.q1].map((v, j) => (
                                <td key={j} style={{ padding:"9px 10px", fontFamily:"'DM Mono',monospace", color: v>= 0 ?
                                    POS : NEG, whiteSpace:"nowrap", fontWeight: v !== 0 ? 700 : 400 }}>{v === 0 ? "—" : fmtSign(v)}</td>
                                ))}
                                <td style={{ padding:"9px 10px", fontFamily:"'DM Mono',monospace", color: r.q1_roi>= 0 ? POS
                                    : NEG, fontWeight: 700 }}>{fmtROI(r.q1_roi)}</td>
                                {[r.jul, r.aug, r.sep, r.q2].map((v, j) => (
                                <td key={j} style={{ padding:"9px 10px", fontFamily:"'DM Mono',monospace", color: v>= 0 ?
                                    POS : NEG, whiteSpace:"nowrap", fontWeight: v !== 0 ? 700 : 400 }}>{v === 0 ? "—" : fmtSign(v)}</td>
                                ))}
                                <td style={{ padding:"9px 10px", fontFamily:"'DM Mono',monospace", color: r.q2_roi>= 0 ? POS
                                    : NEG, fontWeight: 700 }}>{fmtROI(r.q2_roi)}</td>
                                <td style={{ padding:"9px 10px", fontFamily:"'DM Mono',monospace", color: r.year>= 0 ? POS
                                    : NEG, whiteSpace:"nowrap", fontWeight: r.year !== 0 ? 700 : 400 }}>{r.year === 0 ? "—" : fmtSign(r.year)}</td>
                                <td style={{ padding:"9px 10px", fontFamily:"'DM Mono',monospace", color: r.year_roi>= 0 ? POS
                                    : NEG, fontWeight: 700 }}>{fmtROI(r.year_roi)}</td>
                            </tr>
                            ))}
                        </tbody>
                    </table>
                </div>
            </div>
            );
            })()}

        </div>

        {/* Report generating overlay */}
        {reportBusy && (
          <div className="no-print" style={{ position: "fixed", top: 0, left: 0, width: "100%", height: "100%",
            background: "rgba(4,7,13,0.92)", backdropFilter: "blur(4px)", display: "flex", flexDirection: "column",
            justifyContent: "center", alignItems: "center", zIndex: 2000, gap: 16 }}>
            <div style={{ width: 46, height: 46, border: "4px solid var(--border)", borderTopColor: "var(--violet)",
              borderRadius: "50%", animation: "qspin 0.8s linear infinite" }} />
            <div style={{ color: "var(--text)", fontSize: 15, fontWeight: 700 }}>Generating PDF report…</div>
            <div style={{ color: "var(--muted)", fontSize: 12 }}>Rendering charts &amp; tables — this can take a few seconds.</div>
            <style>{`@keyframes qspin { to { transform: rotate(360deg); } }`}</style>
          </div>
        )}

        {/* Print Modal overlay */}
        {showPrintModal && (
          <div className="no-print" style={{ position: "fixed", top: 0, left: 0, width: "100%", height: "100%",
            background: "rgba(4,7,13,0.85)", backdropFilter: "blur(6px)", display: "flex", justifyContent: "center",
            alignItems: "center", zIndex: 1000 }}>
            <div style={{ background: CARD, border: `1px solid ${BORDER}`, borderRadius: 16, padding: 28, width: 470,
              maxWidth: "92%", boxShadow: "0 20px 45px rgba(0,0,0,0.6)" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6 }}>
                <h3 style={{ fontSize: 18, fontWeight: 800, color: "var(--text)", letterSpacing: -0.5 }}>📄 Generate Dashboard Report</h3>
                <button onClick={() => setShowPrintModal(false)} style={{ background: "transparent", border: "none",
                  color: "var(--muted)", fontSize: 24, cursor: "pointer", lineHeight: 1, outline: "none" }}>&times;</button>
              </div>
              <p style={{ color: "var(--muted)", fontSize: 12, marginBottom: 18 }}>
                Pick the sections to include, then download a multi-page PDF report (cover, summary, charts &amp; tables).</p>

              <div style={{ display: "flex", flexDirection: "column", gap: 3, marginBottom: 20 }}>
                {[
                  { id: "summary",   label: "Executive Summary (KPI cards)" },
                  { id: "monthly",   label: "Monthly Report (trend + selected month)" },
                  { id: "quarterly", label: "Quarter Summary (Top/Bottom + full Q1)" },
                  { id: "user",      label: userSearch.trim()
                      ? `User Performance table (filtered: ${userFiltered.length} of ${ranked.length})`
                      : "User Performance table" },
                  { id: "strategy",  label: "Strategy Analysis" },
                  { id: "cash",      label: "Cash / ETF / ATS" },
                ].map(s => (
                  <label key={s.id} style={{ display: "flex", alignItems: "center", gap: 10, padding: "9px 10px",
                    borderRadius: 8, cursor: "pointer", background: printSel[s.id] ? "rgba(167,139,250,0.10)" : "transparent",
                    fontSize: 13, fontWeight: printSel[s.id] ? 700 : 500, color: "var(--text)" }}>
                    <input type="checkbox" checked={printSel[s.id]}
                      onChange={(e) => setPrintSel({ ...printSel, [s.id]: e.target.checked })}
                      style={{ accentColor: "var(--violet)", width: 15, height: 15, cursor: "pointer" }} />
                    {s.label}
                  </label>
                ))}
              </div>

              <div style={{ display: "flex", justifyContent: "space-between", gap: 12, alignItems: "center" }}>
                <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                  <button onClick={() => setPrintSel({ summary: true, monthly: true, quarterly: true, user: true, strategy: true, cash: true })}
                    style={{ background: "transparent", border: "none", color: "var(--violet)", fontSize: 11, fontWeight: 700, cursor: "pointer", outline: "none" }}>Select all</button>
                  <span style={{ color: BORDER }}>|</span>
                  <button onClick={() => setPrintSel({ summary: false, monthly: false, quarterly: false, user: false, strategy: false, cash: false })}
                    style={{ background: "transparent", border: "none", color: "var(--muted)", fontSize: 11, fontWeight: 700, cursor: "pointer", outline: "none" }}>Clear</button>
                </div>
                <div style={{ display: "flex", gap: 10 }}>
                  <button onClick={startPrint} disabled={!Object.values(printSel).some(Boolean)}
                    title="Use the browser print dialog instead"
                    style={{ background: "transparent", border: `1px solid ${BORDER}`,
                    color: "var(--muted)", borderRadius: 8, padding: "10px 16px", fontSize: 12, fontWeight: 700,
                    cursor: Object.values(printSel).some(Boolean) ? "pointer" : "not-allowed", outline: "none" }}>🖨️ Browser Print</button>
                  <button onClick={startReport} disabled={!Object.values(printSel).some(Boolean)}
                    style={{ background: "var(--violet)", border: "none", color: "#000", borderRadius: 8, padding: "10px 22px",
                      fontSize: 13, fontWeight: 800, cursor: Object.values(printSel).some(Boolean) ? "pointer" : "not-allowed",
                      outline: "none", opacity: Object.values(printSel).some(Boolean) ? 1 : 0.5 }}>
                    📄 Generate PDF
                  </button>
                </div>
              </div>
            </div>
          </div>
        )}

        {/* Export Modal overlay */}
        {showExportModal && (
          <div style={{
            position: "fixed",
            top: 0,
            left: 0,
            width: "100%",
            height: "100%",
            background: "rgba(4, 7, 13, 0.85)",
            backdropFilter: "blur(6px)",
            display: "flex",
            justifyContent: "center",
            alignItems: "center",
            zIndex: 1000,
            transition: "all 0.3s ease",
          }}>
            <div style={{
              background: CARD,
              border: `1px solid ${BORDER}`,
              borderRadius: 16,
              padding: 28,
              width: 540,
              maxWidth: "92%",
              boxShadow: "0 20px 45px rgba(0, 0, 0, 0.6), 0 0 30px rgba(0, 229, 255, 0.05)",
              animation: "modalFadeIn 0.2s ease-out",
            }}>
              <style>{`
                @keyframes modalFadeIn {
                  from { transform: scale(0.95); opacity: 0; }
                  to { transform: scale(1); opacity: 1; }
                }
              `}</style>
              
              {/* Modal Title */}
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
                <div>
                  <h3 style={{ fontSize: 18, fontWeight: 800, color: "var(--text)", letterSpacing: -0.5 }}>📥 Export Performance to Excel</h3>
                  <p style={{ color: "var(--muted)", fontSize: 11, marginTop: 4 }}>Select the account scope and specific columns to include in the spreadsheet.</p>
                </div>
                <button 
                  onClick={() => setShowExportModal(false)}
                  style={{
                    background: "transparent",
                    border: "none",
                    color: "#6b8cbb",
                    fontSize: 24,
                    cursor: "pointer",
                    padding: 4,
                    lineHeight: 1,
                    outline: "none"
                  }}
                  onMouseEnter={(e) => e.currentTarget.style.color = ACCENT}
                  onMouseLeave={(e) => e.currentTarget.style.color = "#6b8cbb"}
                >
                  &times;
                </button>
              </div>

              <div style={{ borderBottom: `1px solid ${BORDER}`, marginBottom: 20 }} />

              {/* Scope Section */}
              <div style={{ marginBottom: 22 }}>
                <label style={{ display: "block", color: ACCENT, fontSize: 10, fontWeight: 800, letterSpacing: 1.5, textTransform: "uppercase", marginBottom: 10 }}>1. Select Account Scope</label>
                <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 10 }}>
                  {[
                    { id: "all", label: "All Accounts", count: DATA_ALL.length },
                    { id: "fo", label: "F&O Only", count: DATA.length },
                    { id: "cash", label: "Cash & ETF Only", count: DATA_CASH.length },
                  ].map(opt => (
                    <button
                      key={opt.id}
                      onClick={() => setExportScope(opt.id)}
                      style={{
                        background: exportScope === opt.id ? "rgba(0, 229, 255, 0.12)" : "var(--bg)",
                        border: `1px solid ${exportScope === opt.id ? ACCENT : BORDER}`,
                        color: exportScope === opt.id ? ACCENT : "var(--muted)",
                        borderRadius: 8,
                        padding: "10px 8px",
                        cursor: "pointer",
                        fontWeight: 700,
                        fontSize: 12,
                        transition: "all 0.15s ease",
                        textAlign: "center",
                        outline: "none"
                      }}
                      onMouseEnter={(e) => {
                        if (exportScope !== opt.id) e.currentTarget.style.borderColor = "#6b8cbb";
                      }}
                      onMouseLeave={(e) => {
                        if (exportScope !== opt.id) e.currentTarget.style.borderColor = BORDER;
                      }}
                    >
                      <div style={{ fontSize: 11 }}>{opt.label}</div>
                      <div style={{ fontSize: 9, opacity: 0.7, marginTop: 2 }}>({opt.count} rows)</div>
                    </button>
                  ))}
                </div>
              </div>

              {/* Columns Selection */}
              <div style={{ marginBottom: 24 }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                  <label style={{ color: ACCENT, fontSize: 10, fontWeight: 800, letterSpacing: 1.5, textTransform: "uppercase" }}>2. Select Attributes</label>
                  <div style={{ display: "flex", gap: 8 }}>
                    <button
                      onClick={() => {
                        const updated = {};
                        EXPORT_COLUMNS.forEach(c => updated[c.key] = true);
                        setSelectedCols(updated);
                      }}
                      style={{ background: "transparent", border: "none", color: ACCENT, fontSize: 11, cursor: "pointer", fontWeight: 700, outline: "none" }}
                    >
                      Select All
                    </button>
                    <span style={{ color: "#1e2d4a" }}>|</span>
                    <button
                      onClick={() => {
                        const updated = {};
                        EXPORT_COLUMNS.forEach(c => updated[c.key] = c.key === "code");
                        setSelectedCols(updated);
                      }}
                      style={{ background: "transparent", border: "none", color: "#6b8cbb", fontSize: 11, cursor: "pointer", fontWeight: 700, outline: "none" }}
                    >
                      Deselect All
                    </button>
                  </div>
                </div>

                <div style={{
                  background: "var(--bg)",
                  border: `1px solid ${BORDER}`,
                  borderRadius: 8,
                  padding: 16,
                  display: "grid",
                  gridTemplateColumns: "1fr 1fr",
                  gap: "10px 16px",
                  maxHeight: 220,
                  overflowY: "auto",
                }}>
                  {EXPORT_COLUMNS.map(col => (
                    <label
                      key={col.key}
                      style={{
                        display: "flex",
                        alignItems: "center",
                        gap: 8,
                        fontSize: 12,
                        cursor: col.key === "code" ? "not-allowed" : "pointer",
                        color: col.key === "code" ? "var(--muted2)" : "var(--text)",
                        fontWeight: selectedCols[col.key] ? 600 : 400,
                        opacity: col.key === "code" ? 0.7 : 1,
                      }}
                    >
                      <input
                        type="checkbox"
                        checked={selectedCols[col.key]}
                        disabled={col.key === "code"}
                        onChange={(e) => {
                          if (col.key !== "code") {
                            setSelectedCols({
                              ...selectedCols,
                              [col.key]: e.target.checked
                            });
                          }
                        }}
                        style={{
                          accentColor: ACCENT,
                          cursor: col.key === "code" ? "not-allowed" : "pointer",
                          width: 14,
                          height: 14,
                        }}
                      />
                      {col.label}
                    </label>
                  ))}
                </div>
              </div>

              <div style={{ borderBottom: `1px solid ${BORDER}`, marginBottom: 22 }} />

              {/* Footer / Actions */}
              <div style={{ display: "flex", justifyContent: "flex-end", gap: 12 }}>
                <button
                  onClick={() => setShowExportModal(false)}
                  style={{
                    background: "transparent",
                    border: `1px solid ${BORDER}`,
                    color: "var(--muted)",
                    borderRadius: 8,
                    padding: "10px 20px",
                    fontSize: 13,
                    fontWeight: 700,
                    cursor: "pointer",
                    transition: "all 0.15s ease",
                    outline: "none"
                  }}
                  onMouseEnter={(e) => {
                    e.currentTarget.style.borderColor = "var(--muted)";
                    e.currentTarget.style.color = "var(--text)";
                  }}
                  onMouseLeave={(e) => {
                    e.currentTarget.style.borderColor = BORDER;
                    e.currentTarget.style.color = "var(--muted)";
                  }}
                >
                  Cancel
                </button>
                <button
                  onClick={handleExportExcel}
                  style={{
                    background: ACCENT,
                    border: "none",
                    color: "#000",
                    borderRadius: 8,
                    padding: "10px 24px",
                    fontSize: 13,
                    fontWeight: 800,
                    cursor: "pointer",
                    transition: "all 0.15s ease",
                    boxShadow: `0 4px 14px ${ACCENT}33`,
                    outline: "none"
                  }}
                  onMouseEnter={(e) => {
                    e.currentTarget.style.boxShadow = `0 6px 20px ${ACCENT}55`;
                    e.currentTarget.style.transform = "translateY(-1px)";
                  }}
                  onMouseLeave={(e) => {
                    e.currentTarget.style.boxShadow = `0 4px 14px ${ACCENT}33`;
                    e.currentTarget.style.transform = "translateY(0)";
                  }}
                >
                  Confirm & Export
                </button>
              </div>
            </div>
          </div>
        )}

        <div style={{ textAlign: "center" , color: "var(--border)" , fontSize: 11, marginTop: 20 }}>
            Quant Strategy FY 2026–27 · Data sourced from uploaded Excel · Q1 + Q2 + Q3 (Apr–Dec) · Q4 (Jan–Mar) in progress
        </div>
    </div>
    );
    }


export default Dashboard
