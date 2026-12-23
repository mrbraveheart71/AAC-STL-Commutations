---
name: claims-commutation-history-viewer
description: "Regenerate and republish Hartmut's no-upload 'Claims Commutation History' page from the current Claims Commutation Check - Master.xlsm, any time the master changes or he asks to refresh/update the history viewer."
---

## Trigger

- Hartmut asks to refresh, rebuild, regenerate, or update the "Claims Commutation History" page, the "history viewer", or the "history dashboard".
- Immediately after this session (or another skill in this project, e.g. the New Month build or Apply Recoveries skills) has written a change to the live "Claims Commutation Check - Master.xlsm" workbook in his OneDrive "Claims and Commutations Check" folder. Standing instruction: every time that master workbook is updated, this page must be refreshed and republished too -- do not wait to be asked.
- Do NOT trigger this for changes to the *interactive* Claims Commutation Check tool (the big upload-based compute/inspect artifact) -- that is a separate page with its own publish flow. This skill only rebuilds the read-only, no-upload historical viewer.

## What this page is

A single self-contained HTML file with the entire history baked in as embedded JSON -- no upload, no live compute. It shows, across all months on file (currently Jul 2023 through the latest built month):

- 7 stat tiles (cumulative claims paid, cumulative recoveries, net exposure, active trusts, months on file with date range, current-month claim, current-month recoveries).
- A compact full-width "Program at a glance" strip.
- Deal + Commutation Trust filters (multi-select, searchable, grouped by deal) that apply to the main chart and the Monthly Summary table only -- the by-deal bar charts and Month Detail always show every trust, by design.
- A "Claims paid vs. recoveries" chart with a Cumulative/Monthly toggle (cumulative = running-total line chart; monthly = grouped bar chart) plus a % of claims recovered dashed line on a secondary right axis, and a flexible time range (All/3Y/2Y/1Y).
- Two unfiltered "last 12 months by deal" bar charts: claim and recovery.
- A tabbed table section: "Monthly Summary" (portfolio/filtered rollup, sortable, with reconciliation-status dots) and "Month Detail" (every trust row for one selected month, exactly as it reads on that month's tab -- sectioned by a Deal tab and a column-group tab so it never needs horizontal or excessive vertical scrolling).

Recoveries in this page are always the workbook's own "Negative Claims Entries" (-AO), i.e. "Commutation" -- NOT the separate "Received Amount" (AR) column, which only populates once the treasury/recoveries reconciliation step has run. This is why the current month's recoveries figure is legitimately shown here even before that reconciliation step (the separate "claims-commutation-apply-recoveries" skill) has been applied -- AO is computed as part of the New Month build itself.

Known locations (reuse, do not re-derive or ask Hartmut where things are):

- Master workbook: `Claims and Commutations Check\Claims Commutation Check - Master.xlsm` in his OneDrive "AAC Risk Department - Documents\Structured Portfolio Mgmt\Student Loans" folder.
- Persisted Artifact URL to update in place (pass as `url` to the Artifact tool -- never publish without it or you create a duplicate page): `https://claude.ai/code/artifact/ee05bcf6-6e98-41a3-9f6b-5320ddd964b6`
- OneDrive delivery copy: same folder, filename `Claims_Commutation_History.html` (sits alongside the interactive tool's own `Claims_Commutation_Check.html`).

## Steps

### 1. Get the current master workbook

If this run follows directly from a build/recoveries step in the same session and you already have a freshly-written local copy, you may reuse it. Otherwise stage a fresh copy from OneDrive (never trust a stale local copy -- the user may have opened/saved it in Excel since):

```
mcp__remote-devices__device_stage_files with paths: [
  "C:\\Users\\H_Ott\\OneDrive - Ambac Assurance Corp\\AAC Risk Department - Documents\\Structured Portfolio Mgmt\\Student Loans\\Claims and Commutations Check\\Claims Commutation Check - Master.xlsm"
]
```

This lands it under `/mnt/user-data/uploads/Claims and Commutations Check/Claims Commutation Check - Master.xlsm` in the cloud workspace.

### 2. Regenerate the history dataset

Create `extract_history.js` in your working directory with EXACTLY this content (it is a standalone Node script with no dependencies beyond the `xlsx` package -- `npm install xlsx` if not already present):

```javascript
// Standalone Node extraction of the History dataset, ported verbatim (no DOM,
// no rendering) from the interactive tool's extractMonthHistory/parseLegacyHistory/
// classifyDeal/aggregateMonthForSelection/buildFilteredMonths. Produces one
// JSON blob to embed into the read-only historical viewer -- no upload, no
// live compute, just what's already in the master right now (including the
// current month before recoveries have been checked/applied).
const XLSX = require("xlsx");
const fs = require("fs");

const MONTHS = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];

function parseMonthTabName(name) {
  const m = /^([A-Za-z]{3})[a-z]*\s+(\d{4})$/.exec((name || "").trim());
  if (!m) return null;
  const mi = MONTHS.indexOf(m[1].charAt(0).toUpperCase() + m[1].slice(1, 3).toLowerCase());
  if (mi < 0) return null;
  return { y: parseInt(m[2], 10), m: mi + 1, label: name };
}
function monthKey(p) { return p.y * 12 + (p.m - 1); }
function excelSerialToParts(serial) {
  const ms = Date.UTC(1899, 11, 30) + Math.round(serial) * 86400000;
  const d = new Date(ms);
  return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate() };
}
function cellVal(ws, addr) { const c = ws[addr]; return c ? c.v : undefined; }
function numOr0(v) { return typeof v === "number" ? v : 0; }

function classifyDeal(policy) {
  const p = String(policy || "").trim().toUpperCase();
  if (p === "AB1114BE") return "2007-3";
  if (p === "AB1115BE") return "2007-4";
  if (p === "AB0676BE" || p === "AB0900BE") return "Master Trust";
  return "Other";
}

function parseLegacyHistory(wb) {
  const ws = wb.Sheets["Oct 2024 and Prior"];
  if (!ws || !ws["!ref"]) return [];
  const range = XLSX.utils.decode_range(ws["!ref"]);
  const maxRow = range.e.r + 1;
  const CHECK_COLS = ["A","B","C","D","E","F","G","H","I","J","K"];

  const dateRows = [];
  for (let r = 1; r <= maxRow; r++) {
    const v = cellVal(ws, "A" + r);
    if (typeof v !== "number" || v < 30000 || v > 60000) continue;
    let nonEmpty = 0;
    for (const c of CHECK_COLS) { if (cellVal(ws, c + r) !== undefined) nonEmpty++; }
    if (nonEmpty === 1) dateRows.push(r);
  }

  const TOTAL_LABELS = { "Total:": true, "Total All Deals for month:": true };
  const FIELD_COLS = ["H", "I", "S", "Y", "AE", "AL"];

  const months = [];
  for (let i = 0; i < dateRows.length; i++) {
    const start = dateRows[i];
    const end = i + 1 < dateRows.length ? dateRows[i + 1] - 1 : maxRow;

    let totalRow = null;
    for (let r2 = start; r2 <= end; r2++) {
      const a2 = cellVal(ws, "A" + r2);
      const isTotalish = TOTAL_LABELS[a2] || a2 === undefined;
      if (!isTotalish) continue;
      const hasNum = FIELD_COLS.some((c) => typeof cellVal(ws, c + r2) === "number");
      if (hasNum) totalRow = r2;
    }

    const vals = {};
    FIELD_COLS.forEach((col) => {
      const atTotal = totalRow ? cellVal(ws, col + totalRow) : undefined;
      if (typeof atTotal === "number") { vals[col] = atTotal; return; }
      let sum = 0;
      for (let r3 = start; r3 <= end; r3++) {
        const lbl = cellVal(ws, "A" + r3);
        if (!lbl || typeof lbl !== "string" || lbl === "Trust" || TOTAL_LABELS[lbl]) continue;
        sum += numOr0(cellVal(ws, col + r3));
      }
      vals[col] = sum;
    });

    const worksheetRows = [];
    for (let r4 = start; r4 <= end; r4++) {
      const lbl4 = cellVal(ws, "A" + r4);
      if (!lbl4 || typeof lbl4 !== "string" || lbl4 === "Trust" || TOTAL_LABELS[lbl4]) continue;
      worksheetRows.push({
        name: String(lbl4).trim(), policy: cellVal(ws, "D" + r4), cls: cellVal(ws, "K" + r4),
        piPaid: cellVal(ws, "H" + r4), claim: cellVal(ws, "I" + r4),
        ownedBondReceipts: cellVal(ws, "S" + r4), ownedBondClaimPayment: cellVal(ws, "T" + r4),
        interestEarned: cellVal(ws, "W" + r4), trusteeExp: cellVal(ws, "X" + r4),
        classO: cellVal(ws, "Y" + r4), classI: cellVal(ws, "AE" + r4),
        negativeClaims: cellVal(ws, "AL" + r4),
      });
    }

    const parts = excelSerialToParts(cellVal(ws, "A" + start));
    months.push({
      key: parts.y * 12 + (parts.m - 1), label: MONTHS[parts.m - 1] + " " + parts.y, y: parts.y, m: parts.m,
      legacy: true, trusts: {}, worksheetRows: worksheetRows,
      totals: {
        piPaid: vals.H, claim: vals.I, ownedBondReceipts: vals.S, classIDistrib: vals.AE, classODistrib: vals.Y,
        recoveries: -vals.AL, cumulativeClaim: null,
      },
    });
  }
  return months;
}

function extractMonthHistory(wb) {
  let months = [];
  const trustMeta = {};
  wb.SheetNames.forEach((name) => {
    const p = parseMonthTabName(name);
    if (!p) return;
    const ws = wb.Sheets[name];
    if (!ws) return;
    const trusts = {};
    const worksheetRows = [];
    for (let r = 8; r <= 75; r++) {
      const raw = cellVal(ws, "A" + r);
      if (!raw) continue;
      const nm = String(raw).trim();
      const policy = cellVal(ws, "D" + r);
      const cusip = cellVal(ws, "C" + r);
      const deal = classifyDeal(policy);
      const H = cellVal(ws, "H" + r), I = cellVal(ws, "I" + r);
      if (!trusts[nm]) trusts[nm] = { deal, cusip, H: 0, I: 0, S: 0, AK: 0, AC: 0, AD: 0, AR: 0, AO: 0 };
      const t = trusts[nm];
      if (typeof H === "number") t.H = H;
      if (typeof I === "number") t.I = I;
      t.S += numOr0(cellVal(ws, "S" + r));
      t.AK += numOr0(cellVal(ws, "AK" + r));
      t.AC += numOr0(cellVal(ws, "AC" + r));
      t.AD += numOr0(cellVal(ws, "AD" + r));
      t.AR += numOr0(cellVal(ws, "AR" + r));
      t.AO += numOr0(cellVal(ws, "AO" + r));
      if (!trustMeta[nm]) trustMeta[nm] = { deal, cusip };

      worksheetRows.push({
        name: nm, policy, cusip, cls: cellVal(ws, "K" + r),
        piPaid: H, claim: I,
        ownedBondReceipts: cellVal(ws, "S" + r), ownedBondClaimPayment: cellVal(ws, "T" + r),
        interestEarned: cellVal(ws, "W" + r),
        trusteeExpO: cellVal(ws, "X" + r), trusteeExpI: cellVal(ws, "Y" + r),
        classO1: cellVal(ws, "AC" + r), classORR: cellVal(ws, "AD" + r),
        classIDist: cellVal(ws, "AK" + r), negativeClaims: cellVal(ws, "AO" + r),
        recoveries: cellVal(ws, "AR" + r),
      });
    }
    let recoveriesSum = 0;
    worksheetRows.forEach((row) => { recoveriesSum += -numOr0(row.negativeClaims); });
    // "Reconciled" means the treasury/recoveries file has been applied to this
    // month's tab -- AR ("Received Amount") only gets populated by that step,
    // never by the New Month build alone. The commutation total above (AO)
    // is always available as soon as the month is built, independent of this.
    const arCount = worksheetRows.filter((row) => typeof row.recoveries === "number").length;
    months.push({
      key: monthKey(p), label: name, y: p.y, m: p.m,
      recoveriesReconciled: arCount > 0, reconciledRowCount: arCount, totalRowCount: worksheetRows.length,
      trusts, worksheetRows,
      totals: {
        piPaid: numOr0(cellVal(ws, "H81")),
        claim: numOr0(cellVal(ws, "I81")),
        ownedBondReceipts: numOr0(cellVal(ws, "S81")),
        classIDistrib: numOr0(cellVal(ws, "AK81")),
        classODistrib: numOr0(cellVal(ws, "AC81")) + numOr0(cellVal(ws, "AD81")),
        recoveries: recoveriesSum,
        cumulativeClaim: numOr0(cellVal(ws, "I83")),
      },
    });
  });
  const legacyMonths = parseLegacyHistory(wb);
  months = legacyMonths.concat(months);
  months.sort((a, b) => a.key - b.key);
  const trustList = Object.keys(trustMeta).sort((a, b) => a.localeCompare(b))
    .map((name) => ({ name, deal: trustMeta[name].deal, cusip: trustMeta[name].cusip }));
  return { months, trustList };
}

function buildFullMonths(months) {
  let claimCum = 0, recovCum = 0;
  return months.map((mo) => {
    claimCum += mo.totals.claim;
    recovCum += numOr0(mo.totals.recoveries);
    let trustCount = mo.legacy ? null : Object.keys(mo.trusts).length;
    return {
      key: mo.key, label: mo.label, y: mo.y, m: mo.m, legacy: !!mo.legacy,
      trustCount,
      recoveriesReconciled: mo.legacy ? true : !!mo.recoveriesReconciled,
      reconciledRowCount: mo.reconciledRowCount || 0, totalRowCount: mo.totalRowCount || 0,
      piPaid: mo.totals.piPaid, claim: mo.totals.claim, ownedBondReceipts: mo.totals.ownedBondReceipts,
      classIDistrib: mo.totals.classIDistrib, classODistrib: mo.totals.classODistrib,
      recoveries: mo.totals.recoveries,
      cumulativeClaim: !mo.legacy ? mo.totals.cumulativeClaim : claimCum,
      windowedCumulativeClaim: claimCum, windowedCumulativeRecoveries: recovCum,
      // Full per-trust breakdown (merged by trust name -- H/I are snapshot
      // values per CUSIP tranche, S/AK/AC/AD/AR/AO are additive) so the page
      // can re-derive any deal/trust-filtered aggregate client-side exactly
      // the way the interactive tool's History dashboard did.
      trusts: mo.trusts || {},
      // Row-ordered, unmerged detail -- one entry per sheet row, exactly as
      // WORKSHEET_COLS rendered it in the original tool's "month worksheet"
      // lookup (a trust split across two rows stays two rows here too).
      worksheetRows: mo.worksheetRows || [],
    };
  });
}

// Per-deal monthly claim totals, for the deal-split chart -- dedupes H/I by
// CUSIP within a deal exactly as aggregateMonthForSelection does.
function buildDealSeries(months) {
  const deals = ["Master Trust", "2007-3", "2007-4"];
  return months.filter((mo) => !mo.legacy).map((mo) => {
    const byDeal = {};
    deals.forEach((d) => { byDeal[d] = { claim: 0, cusipSeen: {} }; });
    Object.keys(mo.trusts).forEach((name) => {
      const t = mo.trusts[name];
      const d = t.deal;
      if (!byDeal[d]) return;
      const cu = t.cusip || name;
      if (!byDeal[d].cusipSeen[cu]) { byDeal[d].cusipSeen[cu] = true; byDeal[d].claim += t.I; }
    });
    const row = { key: mo.key, label: mo.label };
    deals.forEach((d) => { row[d] = byDeal[d].claim; });
    return row;
  });
}

// Per-deal monthly recoveries ("Commutation", -AO), for the deal-split
// recovery chart. AO is additive per row and `trusts` already merges rows by
// trust name, so this sums straight across trusts in the deal -- no CUSIP
// dedup needed (unlike claim/P&I, which are per-CUSIP snapshot values).
function buildDealRecoverySeries(months) {
  const deals = ["Master Trust", "2007-3", "2007-4"];
  return months.filter((mo) => !mo.legacy).map((mo) => {
    const byDeal = {};
    deals.forEach((d) => { byDeal[d] = 0; });
    Object.keys(mo.trusts).forEach((name) => {
      const t = mo.trusts[name];
      const d = t.deal;
      if (byDeal[d] === undefined) return;
      byDeal[d] += -numOr0(t.AO);
    });
    const row = { key: mo.key, label: mo.label };
    deals.forEach((d) => { row[d] = byDeal[d]; });
    return row;
  });
}

const masterPath = process.argv[2];
if (!masterPath) { console.error("Usage: node extract_history.js <master.xlsm> [out.json]"); process.exit(1); }
const outPath = process.argv[3] || null;

const buf = fs.readFileSync(masterPath);
const wb = XLSX.read(buf, { type: "buffer", cellFormula: true, cellNF: true });
const { months, trustList } = extractMonthHistory(wb);
const full = buildFullMonths(months);
const dealSeries = buildDealSeries(months);
const dealRecoverySeries = buildDealRecoverySeries(months);

const latest = months[months.length - 1];
const out = {
  generatedAt: new Date().toISOString(),
  asOfLabel: latest.label,
  months: full,
  dealSeries,
  dealRecoverySeries,
  trustList,
  trustCountsByDeal: (() => {
    const counts = {};
    trustList.forEach((t) => { counts[t.deal] = (counts[t.deal] || 0) + 1; });
    return counts;
  })(),
};

if (outPath) {
  fs.writeFileSync(outPath, JSON.stringify(out));
  console.log("Wrote", outPath, "-", full.length, "months,", trustList.length, "trusts");
} else {
  console.log(JSON.stringify(out));
}
```

Run it against the freshly-staged master, writing the JSON to a scratch path:

```bash
node extract_history.js "/mnt/user-data/uploads/Claims and Commutations Check/Claims Commutation Check - Master.xlsm" history_data.json
```

Sanity-check the output before continuing: `node -e 'const d=require("./history_data.json"); console.log(d.months.length, "months", d.trustList.length, "trusts", d.months[d.months.length-1].label, d.months[d.months.length-1].claim, d.months[d.months.length-1].recoveries)'` -- the month count should have grown by exactly one since the last run (or stayed the same if only recoveries were applied to the existing latest month), and the figures should look like real dollar amounts, not zero/NaN.

### 3. Build the page from the template

Create `history_viewer.html` in your working directory with EXACTLY this content -- do not regenerate it from memory or improvise changes; this is the current, user-approved design (dark financial-ops palette shared with the sibling interactive tool; 7 stat tiles incl. current-month claim and recoveries; full-width "Program at a glance"; deal/trust filters; Cumulative/Monthly toggle chart with a flexible time range; unfiltered by-deal claim and recovery bar charts; a Monthly Summary / Month Detail tabbed table, the latter sectioned by Deal tab and column-group tab so it never needs much scrolling):

```html
<title>Claims Commutation History</title>
<style>
  :root{
    --page:#0b0f17; --bg:#0d1320; --surface:#121a2b; --surface-2:#182238; --surface-3:#1d2942;
    --border:#263352; --border-soft:#1c2740; --text:#e9edf7; --text-dim:#aab6cf; --text-mute:#7c88a6;
    --accent:#3987e5; --accent-dim:#2a78d6; --accent-soft:rgba(57,135,229,.14);
    --s-blue:#3987e5; --s-orange:#d95926; --s-aqua:#199e70; --s-violet:#9085e9;
    --good:#0ca30c; --warn:#fab219; --serious:#ec835a; --critical:#d03b3b;
    --grid:#22304e; --chart-surface:#121a2b;
    --radius:10px; --radius-lg:14px;
    --font-ui: system-ui,-apple-system,"Segoe UI",Roboto,Helvetica,Arial,sans-serif;
    --font-mono: ui-monospace,"Cascadia Mono","SFMono-Regular",Consolas,"Liberation Mono",monospace;
    color-scheme: dark;
  }
  *{box-sizing:border-box}
  html,body{margin:0;padding:0}
  body{
    background:var(--page); color:var(--text); font-family:var(--font-ui);
    font-size:14px; line-height:1.5; -webkit-font-smoothing:antialiased;
  }
  ::selection{background:var(--accent-soft)}
  a{color:var(--accent)}
  .num{font-variant-numeric:tabular-nums}
  button{font-family:inherit}

  .wrap{max-width:1280px; margin:0 auto; padding:28px 24px 64px}

  /* ---- header ---- */
  header.page{
    display:flex; align-items:flex-start; justify-content:space-between; gap:24px;
    padding-bottom:22px; margin-bottom:24px; border-bottom:1px solid var(--border-soft);
    flex-wrap:wrap;
  }
  header.page > div:first-child{flex:1 1 420px; min-width:0}
  header.page h1{margin:0 0 4px; font-size:22px; font-weight:650; letter-spacing:-.01em}
  header.page .sub{color:var(--text-dim); font-size:13px; max-width:none}
  .asof{
    display:flex; align-items:center; gap:10px; background:var(--surface); border:1px solid var(--border);
    border-radius:var(--radius); padding:10px 14px; white-space:nowrap;
  }
  .asof .label{color:var(--text-mute); font-size:11px; text-transform:uppercase; letter-spacing:.06em}
  .asof .val{font-weight:650; font-size:15px}
  .pill{
    display:inline-flex; align-items:center; gap:5px; font-size:11px; font-weight:600;
    padding:3px 9px; border-radius:99px; text-transform:uppercase; letter-spacing:.03em;
  }
  .pill.provisional{background:rgba(250,178,25,.14); color:var(--warn)}
  .pill.reconciled{background:rgba(12,163,12,.14); color:var(--good)}
  .pill.legacy{background:var(--surface-3); color:var(--text-mute)}
  .pill .dot{width:6px; height:6px; border-radius:99px; background:currentColor}

  /* ---- stat tiles ---- */
  .stats{display:grid; grid-template-columns:repeat(4,1fr); gap:12px; margin-bottom:24px}
  @media (max-width:900px){ .stats{grid-template-columns:repeat(2,1fr)} }
  @media (max-width:480px){ .stats{grid-template-columns:1fr} }
  .stat{
    background:var(--surface); border:1px solid var(--border); border-radius:var(--radius-lg);
    padding:16px 18px;
  }
  .stat .k{color:var(--text-mute); font-size:11.5px; text-transform:uppercase; letter-spacing:.05em; margin-bottom:8px}
  .stat .v{font-size:24px; font-weight:650; letter-spacing:-.01em}
  .stat .v small{font-size:13px; font-weight:500; color:var(--text-dim)}
  .stat .foot{margin-top:6px; font-size:12px; color:var(--text-mute)}
  .stat.accent-blue .v{color:#6fa8ec}
  .stat.accent-aqua .v{color:#3fc292}

  /* ---- filters ---- */
  .filters-panel{
    background:var(--surface); border:1px solid var(--border); border-radius:var(--radius-lg);
    padding:14px 18px; margin-bottom:20px; display:flex; align-items:center; gap:14px; flex-wrap:wrap;
  }
  .filters-panel .flabel{font-size:11.5px; text-transform:uppercase; letter-spacing:.05em; color:var(--text-mute); font-weight:650}
  .filter-note{font-size:12px; color:var(--text-mute); margin-left:auto}
  .msel{position:relative}
  .msel-btn{
    display:flex; align-items:center; gap:8px; background:var(--surface-2); border:1px solid var(--border);
    border-radius:8px; padding:8px 12px; color:var(--text); font-size:12.5px; cursor:pointer;
  }
  .msel-btn:hover{border-color:var(--accent-dim)}
  .msel-btn .msel-label{color:var(--text-dim)}
  .msel-btn .msel-count{font-weight:650; color:var(--text); background:var(--surface-3); padding:1px 7px; border-radius:99px; font-size:11.5px}
  .msel-panel{
    position:absolute; top:calc(100% + 6px); left:0; z-index:30; background:var(--surface-2); border:1px solid var(--border);
    border-radius:10px; box-shadow:0 14px 36px rgba(0,0,0,.5); width:270px; padding:10px; max-height:360px;
    display:flex; flex-direction:column;
  }
  .msel-panel.hidden{display:none}
  .msel-actions{display:flex; gap:8px; margin-bottom:8px}
  .msel-actions button{flex:1; background:var(--surface-3); border:1px solid var(--border); border-radius:6px; color:var(--text-dim); font-size:11px; padding:5px; cursor:pointer}
  .msel-actions button:hover{color:var(--text); border-color:var(--accent-dim)}
  .msel-search input{width:100%; background:var(--surface); border:1px solid var(--border); border-radius:6px; padding:6px 8px; color:var(--text); font-size:12px; margin-bottom:8px; font-family:inherit}
  .msel-list{overflow-y:auto; flex:1; display:flex; flex-direction:column; gap:1px}
  .msel-group-label{font-size:10px; text-transform:uppercase; letter-spacing:.05em; color:var(--text-mute); padding:7px 6px 3px}
  .msel-item{display:flex; align-items:center; gap:8px; padding:5px 6px; border-radius:5px; font-size:12.5px; cursor:pointer}
  .msel-item:hover{background:var(--surface-3)}
  .msel-item input{accent-color:var(--accent)}
  .msel-empty{color:var(--text-mute); font-size:12px; padding:8px}

  /* ---- panels ---- */
  .panel{
    background:var(--surface); border:1px solid var(--border); border-radius:var(--radius-lg);
    padding:20px 22px 16px; margin-bottom:20px;
  }
  .panel h2{margin:0; font-size:14.5px; font-weight:650}
  .panel .panel-sub{color:var(--text-mute); font-size:12px; margin-top:2px}
  .panel-head{display:flex; align-items:flex-start; justify-content:space-between; gap:16px; margin-bottom:14px; flex-wrap:wrap}
  .legend{display:flex; gap:14px; flex-wrap:wrap}
  .legend-item{display:flex; align-items:center; gap:6px; font-size:12px; color:var(--text-dim)}
  .legend-swatch{width:10px; height:10px; border-radius:2px; flex:none}
  .legend-swatch.line{height:2px; border-radius:1px; width:14px}
  .legend-swatch.dash{height:0; width:14px; border-top:2px dashed currentColor; background:none}

  .range-btns{display:flex; gap:4px}
  .range-btns button{background:var(--surface-2); border:1px solid var(--border); color:var(--text-dim); font-size:11.5px; padding:5px 11px; border-radius:99px; cursor:pointer}
  .range-btns button:hover{color:var(--text)}
  .range-btns button.active{background:var(--accent-soft); border-color:var(--accent-dim); color:var(--accent); font-weight:650}

  .charts-row{display:grid; grid-template-columns:repeat(auto-fit,minmax(320px,1fr)); gap:20px}

  /* ---- program at a glance (compact, full-width) ---- */
  .glance-panel{padding-top:16px; padding-bottom:14px}
  .glance-row{display:grid; grid-template-columns:repeat(6,1fr); gap:0}
  @media (max-width:900px){ .glance-row{grid-template-columns:repeat(3,1fr)} }
  @media (max-width:520px){ .glance-row{grid-template-columns:repeat(2,1fr)} }
  .glance-item{padding:2px 20px; border-left:1px solid var(--border-soft); min-width:0}
  .glance-item:first-child{border-left:none; padding-left:0}
  .glance-item .gk{font-size:10.5px; text-transform:uppercase; letter-spacing:.05em; color:var(--text-mute); margin-bottom:5px}
  .glance-item .gv{font-size:13px; font-weight:650; color:var(--text); line-height:1.4}

  .chart-wrap{position:relative}
  svg.chart{display:block; width:100%; height:auto; overflow:visible}
  .grid-line{stroke:var(--grid); stroke-width:1}
  .axis-label{fill:var(--text-mute); font-size:10.5px; font-family:var(--font-ui)}
  .tooltip{
    position:absolute; pointer-events:none; background:var(--surface-3); border:1px solid var(--border);
    border-radius:8px; padding:8px 11px; font-size:12px; box-shadow:0 8px 24px rgba(0,0,0,.35);
    opacity:0; transform:translate(-50%,-100%); transition:opacity .08s; white-space:nowrap; z-index:5;
  }
  .tooltip .tt-title{font-weight:650; margin-bottom:4px}
  .tooltip .tt-row{display:flex; align-items:center; gap:6px; color:var(--text-dim)}
  .tooltip .tt-row .sw{width:8px; height:8px; border-radius:2px; flex:none}
  .tooltip .tt-row b{color:var(--text); font-variant-numeric:tabular-nums; margin-left:auto; padding-left:10px}
  .crosshair{stroke:var(--text-mute); stroke-width:1; stroke-dasharray:2,3; opacity:0; pointer-events:none}

  /* ---- tabs ---- */
  .tabs{display:flex; gap:18px; border-bottom:1px solid var(--border-soft); margin-bottom:14px}
  .tab-btn{background:none; border:none; color:var(--text-mute); font-size:13px; font-weight:650; padding:8px 2px 10px; cursor:pointer; border-bottom:2px solid transparent; margin-bottom:-1px}
  .tab-btn.active{color:var(--text); border-bottom-color:var(--accent)}
  .tab-btn:hover{color:var(--text)}
  .tab-panel.hidden{display:none}

  .select-input{background:var(--surface-2); border:1px solid var(--border); color:var(--text); font-size:12.5px; padding:7px 10px; border-radius:8px; font-family:inherit; cursor:pointer}

  /* ---- table ---- */
  .table-scroll{overflow-x:auto; border-radius:var(--radius); border:1px solid var(--border-soft)}
  table{width:100%; border-collapse:collapse; font-size:12.5px}
  #month-table{min-width:820px}
  #month-worksheet-table{table-layout:fixed; min-width:0}
  #month-worksheet-table td{vertical-align:middle; line-height:1.35}
  #month-worksheet-table thead th{white-space:normal; line-height:1.25; vertical-align:bottom}
  thead th{
    position:sticky; top:0; background:var(--surface-2); text-align:right; font-weight:650;
    color:var(--text-mute); font-size:11px; text-transform:uppercase; letter-spacing:.04em;
    padding:10px 13px; border-bottom:2px solid var(--border); cursor:default; user-select:none;
    white-space:nowrap;
  }
  thead th:first-child, td:first-child{text-align:left}
  thead th[data-key]{cursor:pointer}
  thead th[data-key]:hover{color:var(--text)}
  thead th.sorted{color:var(--accent)}
  thead th .arrow{font-size:9px; margin-left:3px; opacity:.7}
  tbody td{padding:8px 13px; text-align:right; border-bottom:1px solid var(--border-soft); font-variant-numeric:tabular-nums}
  tbody tr:nth-child(even) td{background:rgba(255,255,255,.014)}
  tbody tr:hover td{background:var(--surface-2)}
  tbody tr.legacy td{color:var(--text-mute); font-style:italic}
  tbody tr.current td{background:rgba(57,135,229,.08) !important}
  tr.year-sep td{background:var(--surface-2) !important; color:var(--text-mute); font-size:10.5px; text-transform:uppercase; letter-spacing:.06em; padding:5px 13px; text-align:left; border-bottom:1px solid var(--border)}
  tfoot .worksheet-total-row td{font-weight:650; border-top:2px solid var(--border); background:var(--surface-2) !important; color:var(--text)}
  .recov-cell{display:flex; align-items:center; justify-content:flex-end; gap:7px}
  .recov-cell .flag{width:7px; height:7px; border-radius:99px; flex:none}
  .recov-cell .flag.ok{background:var(--good); box-shadow:0 0 0 3px rgba(12,163,12,.16)}
  .recov-cell .flag.pending{background:var(--warn); box-shadow:0 0 0 3px rgba(250,178,25,.18)}
  .table-legend{display:flex; gap:16px; flex-wrap:wrap; font-size:12px; color:var(--text-mute); margin-top:2px}
  .table-legend .item{display:flex; align-items:center; gap:6px}
  .table-legend .flag{width:7px; height:7px; border-radius:99px}
  .table-legend .flag.ok{background:var(--good)}
  .table-legend .flag.pending{background:var(--warn)}

  footer{margin-top:28px; padding-top:16px; border-top:1px solid var(--border-soft); color:var(--text-mute); font-size:11.5px; line-height:1.7}
  footer code{font-family:var(--font-mono); background:var(--surface); padding:1px 5px; border-radius:4px; font-size:11px}
</style>

<div class="wrap">
  <header class="page">
    <div>
      <h1>Claims Commutation — Historical Data</h1>
      <div class="sub">Master Trust, NCSLT 2007-3 and NCSLT 2007-4 &mdash; every month on file, straight from the master workbook. No file to open, no upload &mdash; this page always reflects the current numbers.</div>
    </div>
    <div class="asof">
      <div>
        <div class="label">As of</div>
        <div class="val" id="asof-label">&mdash;</div>
      </div>
      <span class="pill" id="asof-pill"></span>
    </div>
  </header>

  <section class="stats" id="stats"></section>

  <section class="panel glance-panel">
    <div class="panel-head" style="margin-bottom:8px">
      <h2>Program at a glance</h2>
    </div>
    <div class="glance-row" id="glance"></div>
  </section>

  <div class="filters-panel" id="filters-panel">
    <span class="flabel">Filter</span>
    <div id="filter-deal-slot"></div>
    <div id="filter-trust-slot"></div>
    <span class="filter-note">Applies to the chart and Monthly Summary table below. The by-deal charts and Month Detail always show every trust.</span>
  </div>

  <section class="panel">
    <div class="panel-head">
      <div>
        <h2>Claims paid vs. recoveries</h2>
        <div class="panel-sub" id="chart-cum-sub">Running total since the earliest tab on file (Jul 2023)</div>
      </div>
      <div style="display:flex; flex-direction:column; align-items:flex-end; gap:8px">
        <div style="display:flex; gap:10px; flex-wrap:wrap; justify-content:flex-end">
          <div class="range-btns" id="view-toggle"></div>
          <div class="range-btns" id="range-btns"></div>
        </div>
        <div class="legend" id="legend-cum"></div>
      </div>
    </div>
    <div class="chart-wrap" id="chart-cum-wrap">
      <svg class="chart" id="chart-cum" viewBox="0 0 1160 320" preserveAspectRatio="none"></svg>
      <div class="tooltip" id="tt-cum"></div>
    </div>
  </section>

  <div class="charts-row">
    <section class="panel">
      <div class="panel-head">
        <div>
          <h2>Monthly claim by deal</h2>
          <div class="panel-sub">Ambac Claim, deduplicated per CUSIP tranche &middot; last 12 months &middot; unfiltered</div>
        </div>
        <div class="legend" id="legend-deal"></div>
      </div>
      <div class="chart-wrap" id="chart-deal-wrap">
        <svg class="chart" id="chart-deal" viewBox="0 0 560 250" preserveAspectRatio="none"></svg>
        <div class="tooltip" id="tt-deal"></div>
      </div>
    </section>

    <section class="panel">
      <div class="panel-head">
        <div>
          <h2>Monthly recovery by deal</h2>
          <div class="panel-sub">Commutation (&minus;AO), same reading as the workbook &middot; last 12 months &middot; unfiltered</div>
        </div>
        <div class="legend" id="legend-deal-recov"></div>
      </div>
      <div class="chart-wrap" id="chart-deal-recov-wrap">
        <svg class="chart" id="chart-deal-recov" viewBox="0 0 560 250" preserveAspectRatio="none"></svg>
        <div class="tooltip" id="tt-deal-recov"></div>
      </div>
    </section>
  </div>

  <section class="panel">
    <div class="tabs">
      <button class="tab-btn active" data-tab="summary" type="button">Monthly Summary</button>
      <button class="tab-btn" data-tab="detail" type="button">Month Detail</button>
    </div>

    <div class="tab-panel" id="tab-summary">
      <div class="panel-head">
        <div class="panel-sub">Click a column to sort. Reflects the deal/trust filter above.</div>
        <div class="table-legend">
          <span class="item"><span class="flag ok"></span> recoveries reconciled for that month</span>
          <span class="item"><span class="flag pending"></span> pending (built, treasury data not yet applied)</span>
        </div>
      </div>
      <div class="table-scroll">
        <table id="month-table">
          <thead>
            <tr>
              <th data-key="label" data-type="str">Month</th>
              <th data-key="trustCount" data-type="num">Trusts</th>
              <th data-key="piPaid" data-type="num">P&amp;I paid</th>
              <th data-key="claim" data-type="num">Claim paid</th>
              <th data-key="recoveries" data-type="num">Recoveries</th>
              <th data-key="cumulativeClaim" data-type="num">Cumulative claim</th>
              <th data-key="ownedBondReceipts" data-type="num">Owned bond receipts</th>
              <th data-key="classIDistrib" data-type="num">Class I distrib.</th>
              <th data-key="classODistrib" data-type="num">Class O distrib.</th>
            </tr>
          </thead>
          <tbody id="month-tbody"></tbody>
        </table>
      </div>
    </div>

    <div class="tab-panel hidden" id="tab-detail">
      <div class="panel-head">
        <div class="panel-sub" id="month-worksheet-caption">One row per trust, exactly as it appears on that month's tab &mdash; independent of the filter above, so this always matches the spreadsheet.</div>
        <select class="select-input" id="month-worksheet-select"></select>
      </div>
      <div style="display:flex; justify-content:space-between; gap:14px; flex-wrap:wrap; margin-bottom:12px">
        <div class="range-btns" id="detail-deal-tabs"></div>
        <div class="range-btns" id="detail-group-tabs"></div>
      </div>
      <div class="table-scroll">
        <table id="month-worksheet-table">
          <thead><tr></tr></thead>
          <tbody></tbody>
          <tfoot></tfoot>
        </table>
      </div>
    </div>
  </section>

  <footer id="footer"></footer>
</div>

<script id="history-data" type="application/json">__HISTORY_JSON__</script>
<script>
(function () {
  "use strict";
  var DATA = JSON.parse(document.getElementById("history-data").textContent);
  var months = DATA.months;
  var dealSeries = DATA.dealSeries;
  var dealRecoverySeries = DATA.dealRecoverySeries;
  var DEALS = ["Master Trust", "2007-3", "2007-4"];
  var DEAL_COLOR = { "Master Trust": "var(--s-blue)", "2007-3": "var(--s-orange)", "2007-4": "var(--s-aqua)" };
  var latest = months[months.length - 1];

  function fmtMoney(v, opts) {
    opts = opts || {};
    if (v === null || v === undefined || isNaN(v)) return "—";
    var neg = v < 0; v = Math.abs(v);
    var s;
    if (opts.compact) {
      if (v >= 1e6) s = "$" + (v / 1e6).toFixed(v >= 1e7 ? 0 : 1) + "M";
      else if (v >= 1e3) s = "$" + (v / 1e3).toFixed(0) + "K";
      else s = "$" + v.toFixed(0);
    } else {
      s = "$" + v.toLocaleString("en-US", { maximumFractionDigits: 0 });
    }
    return (neg ? "−" : "") + s;
  }
  function fmtNum(v) { return (v === null || v === undefined || isNaN(v)) ? "—" : v.toLocaleString("en-US", { maximumFractionDigits: 0 }); }
  function fmtPct(v) { return (v === null || v === undefined || isNaN(v)) ? "—" : v.toFixed(1) + "%"; }
  function numOr0(v) { return typeof v === "number" ? v : 0; }
  function el(tag, attrs, children) {
    var e = document.createElement(tag);
    for (var k in (attrs || {})) e.setAttribute(k, attrs[k]);
    (children || []).forEach(function (c) { if (c !== null && c !== undefined) e.appendChild(typeof c === "string" ? document.createTextNode(c) : c); });
    return e;
  }
  function svgEl(tag, attrs) {
    var e = document.createElementNS("http://www.w3.org/2000/svg", tag);
    for (var k in (attrs || {})) e.setAttribute(k, attrs[k]);
    return e;
  }

  // ---------------- header / as-of ----------------
  document.getElementById("asof-label").textContent = latest.label;
  var pill = document.getElementById("asof-pill");
  if (latest.legacy) {
    pill.className = "pill legacy"; pill.innerHTML = '<span class="dot"></span>portfolio-level';
  } else if (latest.recoveriesReconciled) {
    pill.className = "pill reconciled"; pill.innerHTML = '<span class="dot"></span>recoveries reconciled';
  } else {
    pill.className = "pill provisional"; pill.innerHTML = '<span class="dot"></span>recoveries not yet checked';
  }

  // ---------------- stat tiles (always full portfolio, unfiltered) ----------------
  (function () {
    var totalClaim = latest.cumulativeClaim;
    var totalRecov = latest.windowedCumulativeRecoveries;
    var net = totalClaim - totalRecov;
    var activeTrusts = DATA.trustList.length;
    var monthsTracked = months.length;
    var statsEl = document.getElementById("stats");
    function statTile(cls, k, v, foot) {
      return el("div", { class: "stat " + (cls || "") }, [
        el("div", { class: "k" }, [k]),
        el("div", { class: "v num" }, [v]),
        foot ? el("div", { class: "foot" }, [foot]) : null,
      ]);
    }
    statsEl.appendChild(statTile("accent-blue", "Cumulative claims paid", fmtMoney(totalClaim), "since Jul 2023"));
    statsEl.appendChild(statTile("accent-aqua", "Cumulative recoveries", fmtMoney(totalRecov), "commutation, since Jul 2023"));
    statsEl.appendChild(statTile("", "Net exposure", fmtMoney(net), "claims paid, net of recoveries"));
    statsEl.appendChild(statTile("", "Active trusts", fmtNum(activeTrusts), "across all three deals"));
    statsEl.appendChild(statTile("", "Months on file", fmtNum(monthsTracked), months[0].label + " – " + latest.label));
    statsEl.appendChild(statTile("", latest.label + " claim", fmtMoney(latest.claim), latest.recoveriesReconciled ? "recoveries reconciled" : "recoveries not yet applied"));
    statsEl.appendChild(statTile("accent-aqua", latest.label + " recoveries", fmtMoney(latest.recoveries), latest.recoveriesReconciled ? "recoveries reconciled" : "recoveries not yet applied"));
  })();

  // ---------------- deal / trust filter state + aggregation (ported from the
  // interactive tool's History dashboard, so a filtered view here reproduces
  // exactly what that tool would show for the same selection) ----------------
  var selectedDeals = new Set(DEALS);
  var selectedTrusts = new Set(DATA.trustList.map(function (t) { return t.name; }));

  function computeSelection() {
    var effective = new Set();
    DATA.trustList.forEach(function (t) {
      if (selectedDeals.has(t.deal) && selectedTrusts.has(t.name)) effective.add(t.name);
    });
    return { effective: effective, isFull: effective.size === DATA.trustList.length };
  }

  function aggregateMonthForSelection(month, selectedNames, isFull) {
    if (isFull) {
      return {
        piPaid: month.piPaid, claim: month.claim, ownedBondReceipts: month.ownedBondReceipts,
        classIDistrib: month.classIDistrib, classODistrib: month.classODistrib, recoveries: month.recoveries,
      };
    }
    var cusipSeen = {}, H = 0, I = 0, S = 0, AK = 0, AC = 0, AD = 0, AO = 0;
    for (var name in month.trusts) {
      if (!selectedNames.has(name)) continue;
      var t = month.trusts[name];
      S += t.S; AK += t.AK; AC += t.AC; AD += t.AD; AO += t.AO;
      var cu = t.cusip || name;
      if (!cusipSeen[cu]) { cusipSeen[cu] = true; H += t.H; I += t.I; }
    }
    return { piPaid: H, claim: I, ownedBondReceipts: S, classIDistrib: AK, classODistrib: AC + AD, recoveries: -AO };
  }

  // Builds filtered, chart/table-ready month rows including a windowed
  // running total since the earliest tab present in the (filtered) source --
  // "Oct 2024 and Prior" (legacy, portfolio-level-only) drops out of any
  // deal/trust-narrowed view entirely, since there's no reliable per-trust
  // breakdown to filter it by.
  function buildFilteredMonths(selectedNames, isFull) {
    var source = isFull ? months : months.filter(function (mo) { return !mo.legacy; });
    var claimCum = 0, recovCum = 0;
    return source.map(function (mo) {
      var agg = aggregateMonthForSelection(mo, selectedNames, isFull);
      claimCum += agg.claim; recovCum += numOr0(agg.recoveries);
      var trustCount = 0;
      for (var name in mo.trusts) { if (selectedNames.has(name)) trustCount++; }
      return {
        key: mo.key, label: mo.label, y: mo.y, m: mo.m, legacy: !!mo.legacy,
        trustCount: mo.legacy ? null : trustCount,
        recoveriesReconciled: mo.legacy ? true : !!mo.recoveriesReconciled,
        piPaid: agg.piPaid, claim: agg.claim, ownedBondReceipts: agg.ownedBondReceipts,
        classIDistrib: agg.classIDistrib, classODistrib: agg.classODistrib, recoveries: agg.recoveries,
        cumulativeClaim: (isFull && !mo.legacy) ? mo.cumulativeClaim : claimCum,
        windowedCumulativeClaim: claimCum, windowedCumulativeRecoveries: recovCum,
      };
    });
  }

  // ---- multi-select filter component ----
  function buildMultiSelect(opts) {
    var wrap = el("div", { class: "msel" });
    var btn = el("button", { class: "msel-btn", type: "button" });
    var countSpan = el("span", { class: "msel-count" });
    btn.appendChild(el("span", { class: "msel-label" }, [opts.label + ":"]));
    btn.appendChild(countSpan);

    var panel = el("div", { class: "msel-panel hidden" });
    var allBtn = el("button", { type: "button" }, ["All"]);
    var noneBtn = el("button", { type: "button" }, ["None"]);
    panel.appendChild(el("div", { class: "msel-actions" }, [allBtn, noneBtn]));
    var searchInput = null;
    if (opts.searchable) {
      searchInput = el("input", { type: "text", placeholder: "Search trusts…" });
      panel.appendChild(el("div", { class: "msel-search" }, [searchInput]));
    }
    var list = el("div", { class: "msel-list" });
    panel.appendChild(list);
    wrap.appendChild(btn); wrap.appendChild(panel);

    function updateCount() {
      var n = opts.selected.size, total = opts.items.length;
      countSpan.textContent = n === total ? "All" : (n === 0 ? "None" : n + "/" + total);
    }
    function renderList(filterText) {
      list.innerHTML = "";
      var ft = (filterText || "").trim().toLowerCase();
      var lastGroup, shown = 0;
      opts.items.forEach(function (item) {
        if (ft && item.label.toLowerCase().indexOf(ft) < 0) return;
        shown++;
        if (opts.grouped && item.group !== lastGroup) {
          lastGroup = item.group;
          list.appendChild(el("div", { class: "msel-group-label" }, [item.group]));
        }
        var cb = el("input", { type: "checkbox" });
        cb.checked = opts.selected.has(item.value);
        cb.addEventListener("change", function () {
          if (cb.checked) opts.selected.add(item.value); else opts.selected.delete(item.value);
          updateCount(); opts.onChange();
        });
        var lbl = el("label", { class: "msel-item" }, [cb, el("span", {}, [item.label])]);
        list.appendChild(lbl);
      });
      if (!shown) list.appendChild(el("div", { class: "msel-empty" }, ["No matches"]));
    }
    allBtn.addEventListener("click", function () {
      opts.items.forEach(function (item) { opts.selected.add(item.value); });
      renderList(searchInput ? searchInput.value : ""); updateCount(); opts.onChange();
    });
    noneBtn.addEventListener("click", function () {
      opts.items.forEach(function (item) { opts.selected.delete(item.value); });
      renderList(searchInput ? searchInput.value : ""); updateCount(); opts.onChange();
    });
    if (searchInput) searchInput.addEventListener("input", function () { renderList(searchInput.value); });
    btn.addEventListener("click", function (e) {
      e.stopPropagation();
      var willOpen = panel.classList.contains("hidden");
      document.querySelectorAll(".msel-panel").forEach(function (p) { p.classList.add("hidden"); });
      if (willOpen) panel.classList.remove("hidden");
    });
    document.addEventListener("click", function (e) { if (!wrap.contains(e.target)) panel.classList.add("hidden"); });

    renderList(""); updateCount();
    return wrap;
  }

  function buildFilters() {
    var dealItems = DEALS.map(function (d) { return { value: d, label: d }; });
    document.getElementById("filter-deal-slot").appendChild(buildMultiSelect({
      label: "Deal", items: dealItems, selected: selectedDeals, onChange: onFiltersChanged,
    }));
    var trustItems = DATA.trustList.slice().sort(function (a, b) {
      var da = DEALS.indexOf(a.deal), db = DEALS.indexOf(b.deal);
      return da !== db ? da - db : a.name.localeCompare(b.name);
    }).map(function (t) { return { value: t.name, label: t.name, group: t.deal }; });
    document.getElementById("filter-trust-slot").appendChild(buildMultiSelect({
      label: "Commutation trust", items: trustItems, selected: selectedTrusts, searchable: true, grouped: true,
      onChange: onFiltersChanged,
    }));
  }

  function renderLegend(containerId, items) {
    var c = document.getElementById(containerId);
    c.innerHTML = "";
    items.forEach(function (it) {
      c.appendChild(el("div", { class: "legend-item" }, [
        el("span", { class: "legend-swatch " + (it.dash ? "dash" : "line"), style: it.dash ? "color:" + it.color : "background:" + it.color }), it.label,
      ]));
    });
  }

  // ---------------- combined chart: cumulative $ (left axis) + recovered %
  // (right axis, dashed) -- an explicit ask, with a flexible time range so
  // the dual scale never has to cover more history than you want to look at
  // ---------------- ----------------
  var RANGES = [
    { key: "all", label: "All" },
    { key: "36", label: "3Y" },
    { key: "24", label: "2Y" },
    { key: "12", label: "1Y" },
  ];
  var activeRange = "all";
  var VIEW_MODES = [
    { key: "cumulative", label: "Cumulative" },
    { key: "monthly", label: "Monthly" },
  ];
  var viewMode = "cumulative";

  (function () {
    var wrap = document.getElementById("range-btns");
    RANGES.forEach(function (r) {
      var b = el("button", { type: "button" }, [r.label]);
      if (r.key === activeRange) b.classList.add("active");
      b.addEventListener("click", function () {
        activeRange = r.key;
        wrap.querySelectorAll("button").forEach(function (x) { x.classList.remove("active"); });
        b.classList.add("active");
        renderCombinedChart();
      });
      wrap.appendChild(b);
    });
  })();

  (function () {
    var wrap = document.getElementById("view-toggle");
    VIEW_MODES.forEach(function (v) {
      var b = el("button", { type: "button" }, [v.label]);
      if (v.key === viewMode) b.classList.add("active");
      b.addEventListener("click", function () {
        viewMode = v.key;
        wrap.querySelectorAll("button").forEach(function (x) { x.classList.remove("active"); });
        b.classList.add("active");
        renderCombinedChart();
      });
      wrap.appendChild(b);
    });
  })();

  // Cumulative view: running totals as lines, since "running total" only
  // makes sense drawn continuously. Monthly view: that month's claim and
  // recoveries as grouped bars -- a discrete amount per month reads better
  // as a bar than as a line. Either way, % of claims recovered draws as a
  // dashed line on its own right-hand axis (cumulative ratio in one mode,
  // that month's ratio in the other) rather than a second bolted-on $ scale.
  function renderCombinedChart() {
    var sel = computeSelection();
    var full = buildFilteredMonths(sel.effective, sel.isFull);
    var sub = document.getElementById("chart-cum-sub");
    var filterNote = sel.isFull ? "" : sel.effective.size + "/" + DATA.trustList.length + " trusts selected — ";
    var rangeNote = activeRange === "all" ? "" : " · last " + (parseInt(activeRange, 10) / 12) + " year" + (activeRange === "12" ? "" : "s");
    sub.textContent = filterNote + (viewMode === "cumulative" ? "Running total since the earliest tab on file (Jul 2023)" : "Claim paid and recoveries received, by month") + rangeNote;

    renderLegend("legend-cum", viewMode === "cumulative" ? [
      { color: "#3987e5", label: "Cumulative claim" },
      { color: "#199e70", label: "Cumulative recoveries" },
      { color: "#9085e9", label: "% of claims recovered", dash: true },
    ] : [
      { color: "#3987e5", label: "Claim paid" },
      { color: "#199e70", label: "Recoveries" },
      { color: "#9085e9", label: "% recovered that month", dash: true },
    ]);

    var rows = activeRange === "all" ? full : full.slice(-parseInt(activeRange, 10));
    if (!rows.length) rows = full;

    var svg = document.getElementById("chart-cum");
    svg.innerHTML = "";
    var W = 1160, H = 320, PAD_L = 62, PAD_R = 54, PAD_T = 16, PAD_B = 28;
    var plotW = W - PAD_L - PAD_R, plotH = H - PAD_T - PAD_B;
    var n = rows.length;
    var maxV = 0;
    rows.forEach(function (m) {
      if (viewMode === "cumulative") maxV = Math.max(maxV, m.cumulativeClaim || 0, m.windowedCumulativeRecoveries || 0);
      else maxV = Math.max(maxV, numOr0(m.claim), numOr0(m.recoveries));
    });
    maxV = maxV * 1.12 || 1;
    var maxPct = 0;
    rows.forEach(function (m) {
      var p;
      if (viewMode === "cumulative") p = m.windowedCumulativeClaim > 0 ? (m.windowedCumulativeRecoveries / m.windowedCumulativeClaim) * 100 : null;
      else p = m.claim > 0 ? (numOr0(m.recoveries) / m.claim) * 100 : null;
      m._pct = p;
      if (p !== null) maxPct = Math.max(maxPct, p);
    });
    maxPct = Math.max(20, maxPct * 1.15);

    function x(i) { return PAD_L + (n === 1 ? plotW / 2 : (i / (n - 1)) * plotW); }
    function y(v) { return PAD_T + plotH - (v / maxV) * plotH; }
    function y2(v) { return PAD_T + plotH - (v / maxPct) * plotH; }

    var GRID_N = 4;
    for (var g = 0; g <= GRID_N; g++) {
      var gv = (maxV / GRID_N) * g;
      var gy = y(gv);
      svg.appendChild(svgEl("line", { class: "grid-line", x1: PAD_L, x2: W - PAD_R, y1: gy, y2: gy }));
      var lab = svgEl("text", { class: "axis-label", x: PAD_L - 8, y: gy + 3, "text-anchor": "end" });
      lab.textContent = fmtMoney(gv, { compact: true });
      svg.appendChild(lab);
      var pv = (maxPct / GRID_N) * g;
      var lab2 = svgEl("text", { class: "axis-label", x: W - PAD_R + 10, y: y2(pv) + 3, "text-anchor": "start", fill: "var(--s-violet)" });
      lab2.textContent = pv.toFixed(0) + "%";
      svg.appendChild(lab2);
    }
    var xTickIdx = n <= 6 ? rows.map(function (_, i) { return i; }) : [0, Math.floor((n - 1) * 0.25), Math.floor((n - 1) * 0.5), Math.floor((n - 1) * 0.75), n - 1];
    xTickIdx.forEach(function (i) {
      var lab = svgEl("text", { class: "axis-label", x: x(i), y: H - 8, "text-anchor": i === 0 ? "start" : (i === n - 1 ? "end" : "middle") });
      lab.textContent = rows[i].label;
      svg.appendChild(lab);
    });

    if (viewMode === "cumulative") {
      function pathFor(getV, scaleFn) {
        var d = "", started = false;
        rows.forEach(function (m, i) {
          var v = getV(m);
          if (v === null || v === undefined) { started = false; return; }
          d += (!started ? "M" : "L") + x(i).toFixed(2) + "," + scaleFn(v).toFixed(2) + " ";
          started = true;
        });
        return d;
      }
      svg.appendChild(svgEl("path", { d: pathFor(function (m) { return m.cumulativeClaim; }, y), fill: "none", stroke: "#3987e5", "stroke-width": 2.25, "stroke-linejoin": "round", "stroke-linecap": "round" }));
      svg.appendChild(svgEl("path", { d: pathFor(function (m) { return m.windowedCumulativeRecoveries; }, y), fill: "none", stroke: "#199e70", "stroke-width": 2.25, "stroke-linejoin": "round", "stroke-linecap": "round" }));
      svg.appendChild(svgEl("path", { d: pathFor(function (m) { return m._pct; }, y2), fill: "none", stroke: "#9085e9", "stroke-width": 2, "stroke-dasharray": "5,4", "stroke-linejoin": "round", "stroke-linecap": "round" }));

      var lastRow = rows[n - 1];
      svg.appendChild(svgEl("circle", { cx: x(n - 1), cy: y(lastRow.cumulativeClaim), r: 4, fill: "#3987e5" }));
      svg.appendChild(svgEl("circle", { cx: x(n - 1), cy: y(lastRow.windowedCumulativeRecoveries), r: 4, fill: "#199e70" }));
      if (lastRow._pct !== null) svg.appendChild(svgEl("circle", { cx: x(n - 1), cy: y2(lastRow._pct), r: 3.5, fill: "#9085e9" }));
    } else {
      var groupW = plotW / n;
      var barW = Math.max(2, groupW * 0.58) / 2;
      rows.forEach(function (m, i) {
        var groupX = PAD_L + i * groupW + groupW * 0.21;
        [["claim", "#3987e5"], ["recoveries", "#199e70"]].forEach(function (pair, di) {
          var v = numOr0(m[pair[0]]);
          var bx = groupX + di * barW;
          var by = y(v);
          svg.appendChild(svgEl("rect", {
            x: bx.toFixed(2), y: by.toFixed(2), width: Math.max(1, barW - 1.5).toFixed(2), height: Math.max(0, PAD_T + plotH - by).toFixed(2),
            rx: 2, fill: pair[1],
          }));
        });
      });
      var pd = "", pstarted = false;
      rows.forEach(function (m, i) {
        var v = m._pct;
        if (v === null || v === undefined) { pstarted = false; return; }
        pd += (!pstarted ? "M" : "L") + x(i).toFixed(2) + "," + y2(v).toFixed(2) + " ";
        pstarted = true;
      });
      svg.appendChild(svgEl("path", { d: pd, fill: "none", stroke: "#9085e9", "stroke-width": 2, "stroke-dasharray": "5,4", "stroke-linejoin": "round", "stroke-linecap": "round" }));
    }

    var crosshair = svgEl("line", { class: "crosshair", x1: 0, x2: 0, y1: PAD_T, y2: H - PAD_B });
    svg.appendChild(crosshair);
    var hitArea = svgEl("rect", { x: PAD_L, y: PAD_T, width: plotW, height: plotH, fill: "transparent" });
    svg.appendChild(hitArea);

    var tt = document.getElementById("tt-cum");
    function showAt(i) {
      var m = rows[i];
      crosshair.setAttribute("x1", x(i)); crosshair.setAttribute("x2", x(i)); crosshair.style.opacity = 1;
      tt.innerHTML = "";
      tt.appendChild(el("div", { class: "tt-title" }, [m.label + (m.legacy ? " · portfolio-level" : "")]));
      if (viewMode === "cumulative") {
        tt.appendChild(el("div", { class: "tt-row" }, [el("span", { class: "sw", style: "background:#3987e5" }), "Cumulative claim", el("b", {}, [fmtMoney(m.cumulativeClaim)])]));
        tt.appendChild(el("div", { class: "tt-row" }, [el("span", { class: "sw", style: "background:#199e70" }), "Cumulative recoveries", el("b", {}, [fmtMoney(m.windowedCumulativeRecoveries)])]));
      } else {
        tt.appendChild(el("div", { class: "tt-row" }, [el("span", { class: "sw", style: "background:#3987e5" }), "Claim paid", el("b", {}, [fmtMoney(m.claim)])]));
        tt.appendChild(el("div", { class: "tt-row" }, [el("span", { class: "sw", style: "background:#199e70" }), "Recoveries", el("b", {}, [fmtMoney(m.recoveries)])]));
      }
      tt.appendChild(el("div", { class: "tt-row" }, [el("span", { class: "sw", style: "background:#9085e9" }), "% recovered", el("b", {}, [fmtPct(m._pct)])]));
      var svgRect = svg.getBoundingClientRect();
      var relX = (x(i) / W) * svgRect.width;
      tt.style.left = relX + "px";
      var topV = viewMode === "cumulative" ? Math.max(m.cumulativeClaim, m.windowedCumulativeRecoveries) : Math.max(numOr0(m.claim), numOr0(m.recoveries));
      tt.style.top = (y(topV) / H) * svgRect.height - 10 + "px";
      tt.style.opacity = 1;
    }
    function hide() { crosshair.style.opacity = 0; tt.style.opacity = 0; }
    hitArea.addEventListener("mousemove", function (e) {
      var rect = svg.getBoundingClientRect();
      var relX = (e.clientX - rect.left) / rect.width * W;
      var i = Math.round(((relX - PAD_L) / plotW) * (n - 1));
      i = Math.max(0, Math.min(n - 1, i));
      showAt(i);
    });
    hitArea.addEventListener("mouseleave", hide);
  }

  // ---------------- deal split bar charts (unfiltered, last 12mo) ----------------
  function renderDealBarChart(svgId, wrapId, ttId, legendId, series12, valueLabel) {
    renderLegend(legendId, DEALS.map(function (d) { return { color: DEAL_COLOR[d], label: d }; }));
    var svg = document.getElementById(svgId);
    var W = 560, H = 250, PAD_L = 52, PAD_R = 10, PAD_T = 12, PAD_B = 24;
    var plotW = W - PAD_L - PAD_R, plotH = H - PAD_T - PAD_B;
    var series = series12.slice(-12);
    var n = series.length;
    var maxV = 0;
    series.forEach(function (row) { DEALS.forEach(function (d) { maxV = Math.max(maxV, row[d] || 0); }); });
    maxV = maxV * 1.12 || 1;
    var groupW = plotW / n;
    var barW = Math.max(4, groupW * 0.62) / DEALS.length;

    function y(v) { return PAD_T + plotH - (v / maxV) * plotH; }
    var GRID_N = 3;
    for (var g = 0; g <= GRID_N; g++) {
      var gv = (maxV / GRID_N) * g, gy = y(gv);
      svg.appendChild(svgEl("line", { class: "grid-line", x1: PAD_L, x2: W - PAD_R, y1: gy, y2: gy }));
      var lab = svgEl("text", { class: "axis-label", x: PAD_L - 6, y: gy + 3, "text-anchor": "end" });
      lab.textContent = fmtMoney(gv, { compact: true });
      svg.appendChild(lab);
    }

    var tt = document.getElementById(ttId);

    series.forEach(function (row, i) {
      var groupX = PAD_L + i * groupW + groupW * 0.19;
      DEALS.forEach(function (d, di) {
        var v = row[d] || 0;
        var bx = groupX + di * barW;
        var by = y(v);
        var rect = svgEl("rect", {
          x: bx.toFixed(2), y: by.toFixed(2), width: Math.max(1, barW - 2).toFixed(2), height: Math.max(0, PAD_T + plotH - by).toFixed(2),
          rx: 2, fill: DEAL_COLOR[d],
        });
        rect.addEventListener("mouseenter", function () {
          tt.innerHTML = "";
          tt.appendChild(el("div", { class: "tt-title" }, [row.label]));
          DEALS.forEach(function (d2) {
            tt.appendChild(el("div", { class: "tt-row" }, [el("span", { class: "sw", style: "background:" + DEAL_COLOR[d2] }), d2, el("b", {}, [fmtMoney(row[d2])])]));
          });
          var svgRect = svg.getBoundingClientRect();
          tt.style.left = ((bx + barW / 2) / W) * svgRect.width + "px";
          tt.style.top = (by / H) * svgRect.height - 10 + "px";
          tt.style.opacity = 1;
        });
        rect.addEventListener("mouseleave", function () { tt.style.opacity = 0; });
        svg.appendChild(rect);
      });
      if (i === 0 || i === n - 1 || i === Math.floor((n - 1) / 2)) {
        var lab = svgEl("text", { class: "axis-label", x: groupX + (barW * DEALS.length) / 2, y: H - 6, "text-anchor": "middle" });
        lab.textContent = row.label.split(" ")[0];
        svg.appendChild(lab);
      }
    });
  }

  renderDealBarChart("chart-deal", "chart-deal-wrap", "tt-deal", "legend-deal", dealSeries, "Claim");
  renderDealBarChart("chart-deal-recov", "chart-deal-recov-wrap", "tt-deal-recov", "legend-deal-recov", dealRecoverySeries, "Recoveries");

  // ---------------- program at a glance (unfiltered, compact full-width row) ----------------
  (function () {
    var g = document.getElementById("glance");
    var rows = [
      ["Deals tracked", DEALS.join(", ")],
      ["Trusts per deal", DEALS.map(function (d) { return d + " (" + (DATA.trustCountsByDeal[d] || 0) + ")"; }).join(" · ")],
      ["Earliest month", months[0].label + (months[0].legacy ? " (portfolio-level)" : "")],
      ["Latest month", latest.label],
      ["This month's status", latest.recoveriesReconciled ? "Reconciled (" + latest.reconciledRowCount + "/" + latest.totalRowCount + " rows)" : "Treasury recoveries file not yet applied"],
      ["Data generated", new Date(DATA.generatedAt).toLocaleString("en-US", { dateStyle: "medium", timeStyle: "short" })],
    ];
    rows.forEach(function (r) {
      g.appendChild(el("div", { class: "glance-item" }, [
        el("div", { class: "gk" }, [r[0]]),
        el("div", { class: "gv" }, [r[1]]),
      ]));
    });
  })();

  // ---------------- tabs ----------------
  document.querySelectorAll(".tab-btn").forEach(function (btn) {
    btn.addEventListener("click", function () {
      document.querySelectorAll(".tab-btn").forEach(function (b) { b.classList.remove("active"); });
      btn.classList.add("active");
      document.querySelectorAll(".tab-panel").forEach(function (p) { p.classList.add("hidden"); });
      document.getElementById("tab-" + btn.getAttribute("data-tab")).classList.remove("hidden");
    });
  });

  // ---------------- monthly summary table (filtered, sortable) ----------------
  function magBarStyle(v, max, rgba) {
    var pct = max > 0 ? Math.max(0, Math.min(100, (numOr0(v) / max) * 100)) : 0;
    return "background:linear-gradient(to right," + rgba + " " + pct.toFixed(1) + "%,transparent " + pct.toFixed(1) + "%);";
  }
  var sortKey = "key", sortDir = -1;
  function renderMonthTable() {
    var sel = computeSelection();
    var filtered = buildFilteredMonths(sel.effective, sel.isFull);
    var rows = filtered.slice().sort(function (a, b) {
      var av = a[sortKey], bv = b[sortKey];
      if (typeof av === "string") return sortDir * String(av).localeCompare(String(bv));
      return sortDir * ((av || 0) - (bv || 0));
    });
    var maxClaim = Math.max.apply(null, filtered.map(function (mo) { return numOr0(mo.claim); }).concat([0]));
    var maxRecov = Math.max.apply(null, filtered.map(function (mo) { return numOr0(mo.recoveries); }).concat([0]));
    var tbody = document.getElementById("month-tbody");
    tbody.innerHTML = "";
    var lastYear = null;
    rows.forEach(function (m) {
      if (sortKey === "key" && m.y !== lastYear) {
        lastYear = m.y;
        tbody.appendChild(el("tr", { class: "year-sep" }, [el("td", { colspan: "9" }, [String(m.y)])]));
      }
      var tr = el("tr", { class: (m.legacy ? "legacy " : "") + (m.key === latest.key ? "current" : "") });
      tr.appendChild(el("td", {}, [m.label + (m.legacy ? " *" : "")]));
      tr.appendChild(el("td", {}, [m.legacy ? "—" : String(m.trustCount)]));
      tr.appendChild(el("td", {}, [fmtMoney(m.piPaid)]));
      tr.appendChild(el("td", { style: magBarStyle(m.claim, maxClaim, "rgba(57,135,229,.16)") }, [fmtMoney(m.claim)]));
      var recovTd = el("td", { style: magBarStyle(m.recoveries, maxRecov, "rgba(25,158,112,.16)") }, []);
      var flag = el("span", { class: "flag " + (m.recoveriesReconciled ? "ok" : "pending") });
      recovTd.appendChild(el("div", { class: "recov-cell" }, [fmtMoney(m.recoveries), flag]));
      tr.appendChild(recovTd);
      tr.appendChild(el("td", {}, [fmtMoney(m.cumulativeClaim)]));
      tr.appendChild(el("td", {}, [fmtMoney(m.ownedBondReceipts)]));
      tr.appendChild(el("td", {}, [fmtMoney(m.classIDistrib)]));
      tr.appendChild(el("td", {}, [fmtMoney(m.classODistrib)]));
      tbody.appendChild(tr);
    });
  }
  document.querySelectorAll("#month-table thead th").forEach(function (th) {
    th.addEventListener("click", function () {
      var key = th.getAttribute("data-key");
      if (sortKey === key) sortDir = -sortDir; else { sortKey = key; sortDir = -1; }
      document.querySelectorAll("#month-table thead th").forEach(function (t) {
        t.classList.remove("sorted");
        var a = t.querySelector(".arrow"); if (a) t.removeChild(a);
      });
      th.classList.add("sorted");
      var arrow = document.createElement("span"); arrow.className = "arrow"; arrow.textContent = sortDir === 1 ? "▲" : "▼";
      th.appendChild(arrow);
      renderMonthTable();
    });
  });

  function onFiltersChanged() { renderCombinedChart(); renderMonthTable(); }

  // ---------------- month detail: full per-trust worksheet for one month,
  // independent of the filter, one row per sheet row exactly as it reads on
  // that month's tab. Sectioned two ways to cut both the vertical and
  // horizontal scroll a flat 53-row x 16-column table forced: a Deal tab
  // narrows the rows (48 trusts split ~16/16/16), and a column-group tab
  // narrows which measures show at once (identity columns always shown) --
  // together the visible table usually needs no scrolling at all. ----------------
  function classifyDeal(policy) {
    var p = String(policy || "").trim().toUpperCase();
    if (p === "AB1114BE") return "2007-3";
    if (p === "AB1115BE") return "2007-4";
    if (p === "AB0676BE" || p === "AB0900BE") return "Master Trust";
    return "Other";
  }
  var WORKSHEET_COLS = [
    { key: "name", label: "Trust", align: "left" },
    { key: "policy", label: "Policy #", align: "left" },
    { key: "cusip", label: "CUSIP", align: "left" },
    { key: "cls", label: "Class", align: "left" },
    { key: "piPaid", label: "P&I / Interest Paid", money: true },
    { key: "claim", label: "Ambac Claim", money: true },
    { key: "ownedBondReceipts", label: "Owned Bond Receipts", money: true },
    { key: "ownedBondClaimPayment", label: "Owned Bond Claim Pmt", money: true },
    { key: "interestEarned", label: "Interest Earned", money: true },
    { key: "trusteeExpO", label: "Trustee Exp — Class O", money: true },
    { key: "trusteeExpI", label: "Trustee Exp — Class I", money: true },
    { key: "classO1", label: "Class O-1 Distrib.", money: true },
    { key: "classORR", label: "Class O-RR Distrib.", money: true },
    { key: "classIDist", label: "Class I Distrib.", money: true },
    { key: "negativeClaims", label: "Negative Claims", money: true },
    { key: "recoveries", label: "Recoveries Received", money: true },
  ];
  var WORKSHEET_COLS_BY_KEY = {};
  WORKSHEET_COLS.forEach(function (c) { WORKSHEET_COLS_BY_KEY[c.key] = c; });
  var WORKSHEET_IDENTITY = ["name", "policy", "cusip", "cls"];
  var WORKSHEET_GROUPS = [
    { key: "claims", label: "Claims & P&I", cols: ["piPaid", "claim"] },
    { key: "bond", label: "Bond Cash Flow", cols: ["ownedBondReceipts", "ownedBondClaimPayment", "interestEarned"] },
    { key: "trustee", label: "Trustee & Distributions", cols: ["trusteeExpO", "trusteeExpI", "classO1", "classORR", "classIDist"] },
    { key: "recoveries", label: "Recoveries", cols: ["negativeClaims", "recoveries"] },
  ];
  var COL_WIDTH = { name: 230, policy: 90, cusip: 90, cls: 74 };
  function widthFor(key) { return COL_WIDTH[key] || 140; }
  var DEAL_TABS = ["All"].concat(DEALS);
  var detailDealTab = "All";
  var detailGroupKey = "claims";

  function normalizeWorksheetRow(row, legacy) {
    if (!legacy) return row;
    return {
      name: row.name, policy: row.policy, cusip: undefined, cls: row.cls,
      piPaid: row.piPaid, claim: row.claim,
      ownedBondReceipts: row.ownedBondReceipts, ownedBondClaimPayment: row.ownedBondClaimPayment,
      interestEarned: row.interestEarned,
      trusteeExpO: row.trusteeExp, trusteeExpI: undefined,
      classO1: row.classO, classORR: undefined,
      classIDist: row.classI, negativeClaims: row.negativeClaims,
      recoveries: undefined,
    };
  }
  function currentDetailMonth() {
    var v = document.getElementById("month-worksheet-select").value;
    return months.filter(function (m) { return String(m.key) === v; })[0] || latest;
  }
  function renderMonthWorksheet() {
    var month = currentDetailMonth();
    var caption = document.getElementById("month-worksheet-caption");
    var theadRow = document.querySelector("#month-worksheet-table thead tr");
    var tbody = document.querySelector("#month-worksheet-table tbody");
    var tfoot = document.querySelector("#month-worksheet-table tfoot");
    theadRow.innerHTML = ""; tbody.innerHTML = ""; tfoot.innerHTML = "";

    var group = WORKSHEET_GROUPS.filter(function (g) { return g.key === detailGroupKey; })[0] || WORKSHEET_GROUPS[0];
    var cols = WORKSHEET_IDENTITY.concat(group.cols).map(function (k) { return WORKSHEET_COLS_BY_KEY[k]; });

    cols.forEach(function (c) {
      theadRow.appendChild(el("th", { style: (c.align === "left" ? "text-align:left;" : "") + "width:" + widthFor(c.key) + "px" }, [c.label]));
    });

    var allRows = (month.worksheetRows || []).map(function (r) { return normalizeWorksheetRow(r, month.legacy); });
    var rows = detailDealTab === "All" ? allRows : allRows.filter(function (r) { return classifyDeal(r.policy) === detailDealTab; });
    rows.forEach(function (r) {
      tbody.appendChild(el("tr", {}, cols.map(function (c) {
        var v = r[c.key];
        return el("td", { style: c.align === "left" ? "text-align:left" : "" }, [c.money ? fmtMoney(v) : ((v || v === 0) ? String(v) : "—")]);
      })));
    });

    var totals = {};
    cols.forEach(function (c) { if (c.money) totals[c.key] = 0; });
    rows.forEach(function (r) { cols.forEach(function (c) { if (c.money) totals[c.key] += numOr0(r[c.key]); }); });
    tfoot.appendChild(el("tr", { class: "worksheet-total-row" }, cols.map(function (c, i) {
      if (i === 0) return el("td", { style: "text-align:left" }, ["Total (" + rows.length + " row" + (rows.length === 1 ? "" : "s") + ")"]);
      if (!c.money) return el("td", {}, [""]);
      return el("td", {}, [fmtMoney(totals[c.key])]);
    })));

    var base = month.legacy
      ? "From \"Oct 2024 and Prior\" — this era doesn't split trustee expenses or Class O by sub-class, has no CUSIP column, and predates bank-received recoveries tracking, so those columns read “—”. "
      : "From the \"" + month.label + "\" tab, one row per trust exactly as it appears there — independent of the filter above. ";
    caption.textContent = base + (detailDealTab === "All" ? "All deals" : detailDealTab + " only") + " · " + group.label + " · " + rows.length + " row" + (rows.length === 1 ? "" : "s") + ".";
  }
  function buildDetailTabs() {
    var dealWrap = document.getElementById("detail-deal-tabs");
    DEAL_TABS.forEach(function (d) {
      var b = el("button", { type: "button" }, [d]);
      if (d === detailDealTab) b.classList.add("active");
      b.addEventListener("click", function () {
        detailDealTab = d;
        dealWrap.querySelectorAll("button").forEach(function (x) { x.classList.remove("active"); });
        b.classList.add("active");
        renderMonthWorksheet();
      });
      dealWrap.appendChild(b);
    });
    var groupWrap = document.getElementById("detail-group-tabs");
    WORKSHEET_GROUPS.forEach(function (grp) {
      var b = el("button", { type: "button" }, [grp.label]);
      if (grp.key === detailGroupKey) b.classList.add("active");
      b.addEventListener("click", function () {
        detailGroupKey = grp.key;
        groupWrap.querySelectorAll("button").forEach(function (x) { x.classList.remove("active"); });
        b.classList.add("active");
        renderMonthWorksheet();
      });
      groupWrap.appendChild(b);
    });
  }
  (function () {
    var select = document.getElementById("month-worksheet-select");
    months.slice().reverse().forEach(function (mo) {
      select.appendChild(el("option", { value: String(mo.key) }, [mo.label + (mo.legacy ? " *" : "")]));
    });
    select.onchange = function () { renderMonthWorksheet(); };
    buildDetailTabs();
    renderMonthWorksheet();
  })();

  // ---------------- boot ----------------
  buildFilters();
  renderCombinedChart();
  renderMonthTable();

  // ---------------- footer ----------------
  document.getElementById("footer").innerHTML =
    "Source: <code>Claims Commutation Check - Master.xlsm</code>, as of " + latest.label + ". " +
    "Recoveries figures are the workbook's own \"Negative Claims Entries\" (Commutation) total, computed as soon as a month is built &mdash; not dependent on the separate treasury/recoveries reconciliation step. " +
    "\"Oct 2024 and Prior\" is portfolio-level only; no per-trust or per-deal breakdown exists for that period, so it drops out of any deal/trust-filtered view. " +
    "Generated " + new Date(DATA.generatedAt).toLocaleString("en-US", { dateStyle: "medium", timeStyle: "short" }) + ".";
})();
</script>
```

### 4. Substitute the data into the template

The template contains exactly one occurrence of the literal placeholder `__HISTORY_JSON__` inside `<script id="history-data" type="application/json">`. Substitute the JSON from step 2 into it, escaping any literal `</script>` sequence so it can't break out of the tag (none is expected in this numeric/string data, but escape defensively):

```javascript
const fs = require("fs");
const html = fs.readFileSync("history_viewer.html", "utf8");
const json = fs.readFileSync("history_data.json", "utf8");
const safeJson = json.replace(/<\/script/gi, "<\\/script");
if (!html.includes("__HISTORY_JSON__")) throw new Error("placeholder not found");
const out = html.replace("__HISTORY_JSON__", () => safeJson);
fs.writeFileSync("history_viewer_final.html", out);
```

### 5. Validate before publishing

Render the built file headlessly (Chromium is pre-installed at `/opt/pw-browsers/chromium`; Playwright is already configured to find it) and confirm: zero page/console errors, no page-level horizontal scroll, both deal bar charts and the combined chart render (3 `<svg>` elements), and the Monthly Summary table has rows.

```javascript
const { chromium } = require("playwright");
const path = require("path");
(async () => {
  const browser = await chromium.launch({ executablePath: "/opt/pw-browsers/chromium" });
  const page = await browser.newPage({ viewport: { width: 1440, height: 1000 } });
  const errors = [];
  page.on("pageerror", e => errors.push("PAGE ERROR: " + e.message));
  page.on("console", msg => { if (msg.type() === "error") errors.push("CONSOLE ERROR: " + msg.text()); });
  await page.goto("file://" + path.resolve("history_viewer_final.html"), { waitUntil: "networkidle" });
  await page.waitForTimeout(400);
  const hasHScroll = await page.evaluate(() => document.documentElement.scrollWidth > document.documentElement.clientWidth);
  const svgCount = await page.evaluate(() => document.querySelectorAll("svg").length);
  const tableRows = await page.evaluate(() => document.querySelectorAll("#month-tbody tr").length);
  console.log("errors:", JSON.stringify(errors), "hScroll:", hasHScroll, "svgCount:", svgCount, "tableRows:", tableRows);
  if (errors.length || hasHScroll || svgCount < 3 || tableRows < 1) throw new Error("validation failed -- see output above");
  await browser.close();
})();
```

If validation fails, stop and diagnose before publishing -- do not ship a broken page. A common cause is the placeholder substitution not running (raw `__HISTORY_JSON__` left in the file) or a JSON size/escaping issue.

### 6. Publish and deliver

1. **Artifact** -- publish `history_viewer_final.html`, passing `url: "https://claude.ai/code/artifact/ee05bcf6-6e98-41a3-9f6b-5320ddd964b6"` so it updates the existing page in place rather than creating a duplicate. Keep the description along the lines of: "Always-current historical view of claims paid vs. recoveries across Master Trust, 2007-3, and 2007-4 — cumulative/monthly toggle, deal filters, and a sectioned month-level detail view." Omit `favicon` on this redeploy (it's already set to 📈 and should stay stable).
2. **SendUserFile** -- send `history_viewer_final.html` into the conversation so Hartmut has a preview/download card.
3. **OneDrive copy** -- `device_commit_files` the same file to `Claims and Commutations Check\Claims_Commutation_History.html` (same folder as the master workbook), using the `file_uuid` SendUserFile returned. This keeps the pattern of also having a working copy sitting next to the workbook, matching the sibling interactive tool's `Claims_Commutation_Check.html`.

Report back in one or two sentences: confirm the page was refreshed, state the new "as of" month, and give the artifact link (Cowork's card already surfaces it — don't paste the raw URL unless asked).

## Verification

- `node -e` sanity check on the extracted JSON (step 2) shows a plausible, non-zero current-month claim/recoveries figure and a month count that only grew by the expected amount since the last run.
- Headless render check (step 5) passes: zero JS/console errors, no page-level horizontal scroll, 3 SVGs present, Monthly Summary table populated.
- The Artifact publish call used the existing URL (`...artifact/ee05bcf6-...`) -- confirm the tool's response does NOT say a new artifact was created.
- `device_commit_files` in step 6 reports the OneDrive path in `written`, not `rejected`.
- Do not modify the template's design (layout, palette, chart mechanics, filters, tabs) on a routine data refresh -- only change it if Hartmut explicitly asks for a design change in the same turn, in which case treat that as a one-off edit to the template embedded in this skill (and mention to Hartmut that the skill should be updated to match, if he wants that persisted for next time).