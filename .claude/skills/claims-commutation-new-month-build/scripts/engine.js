// Claims Commutation engine — port of the validated Python replica of the VBA macros.
// Designed to work identically in Node (for testing, via readFileSync buffers) and in
// the browser (via ArrayBuffer from FileReader) — all XLSX/XLS parsing goes through
// SheetJS's XLSX.read(buffer, {type:'array'|'buffer', ...}).

function parseAmount(v) {
  if (v === null || v === undefined || v === "") return 0;
  if (typeof v === "number") return v;
  let s = String(v).trim().replace(/\$/g, "").replace(/,/g, "");
  s = s.replace(/\(/g, "-").replace(/\)/g, "");
  const n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

function normalizeHeader(v) {
  if (v === null || v === undefined) return "";
  let s = String(v);
  s = s.replace(/[\r\n]/g, " ");
  s = s.replace(/ /g, " ");
  s = s.replace(/[\s()."\-_/\\:;,]/g, "");
  return s.toUpperCase();
}

// ---- sheet-to-array-of-arrays helper (SheetJS) ----
function sheetToAOA(ws, opts) {
  return XLSX.utils.sheet_to_json(ws, Object.assign({ header: 1, raw: true, defval: null }, opts || {}));
}

// ============================================================
// 1) UpdateClaimsMasterTrust — AB0676BE / AB0900BE (unprotected) -> col I, first-match-only per CUSIP
// ============================================================
function importClaimScheduleMasterTrust(wb) {
  const ws = wb.Sheets[wb.SheetNames[0]];
  const aoa = sheetToAOA(ws);
  let cusipCol = -1, claimCol = -1, headerRow = -1;
  for (let r = 0; r < Math.min(30, aoa.length); r++) {
    const row = aoa[r] || [];
    for (let c = 0; c < row.length; c++) {
      const norm = normalizeHeader(row[c]);
      if (!norm) continue;
      if (norm.includes("CUSIP")) { cusipCol = c; headerRow = Math.max(headerRow, r); }
      if (norm.includes("TOTAL") && norm.includes("CLAIM") && (norm.includes("AMOUNT") || norm.includes("AMT"))) {
        claimCol = c; headerRow = Math.max(headerRow, r);
      }
    }
  }
  const totals = {};
  if (cusipCol < 0 || claimCol < 0) return totals;
  let r = headerRow + 1;
  while (r < aoa.length) {
    const row = aoa[r] || [];
    const cusip = row[cusipCol];
    if (cusip === null || cusip === undefined || String(cusip).trim() === "") break;
    const key = String(cusip).trim();
    const amt = parseAmount(row[claimCol]);
    totals[key] = (totals[key] || 0) + amt;
    r++;
  }
  return totals;
}

// Accepts any number of workbooks after trustRows, as individual args and/or
// arrays (so both updateClaimsMasterTrust(trustRows, wbA, wbB) and
// updateClaimsMasterTrust(trustRows, [wbA, wbB, wbC]) work) -- the routine
// matches each workbook's CUSIPs independently, so the caller doesn't need to
// know which policy (AB0676BE/AB0900BE/etc) a given file belongs to.
function updateClaimsMasterTrust(trustRows) {
  const wbList = [];
  for (let i = 1; i < arguments.length; i++) {
    const a = arguments[i];
    if (!a) continue;
    if (Array.isArray(a)) a.forEach((x) => { if (x) wbList.push(x); });
    else wbList.push(a);
  }
  const results = {}; // row -> amount
  for (const wb of wbList) {
    if (!wb) continue;
    const totals = importClaimScheduleMasterTrust(wb);
    for (const cusip in totals) {
      const sorted = trustRows.slice().sort((a, b) => a.row - b.row);
      for (const t of sorted) {
        if (String(t.cusip || "").trim().toUpperCase() === cusip.toUpperCase()) {
          if (!(t.row in results)) results[t.row] = totals[cusip];
          break;
        }
      }
    }
  }
  return results;
}

// ============================================================
// 2) UpdateClaimData0703_0704 — 2007-3 / 2007-4 Claim Schedule Application -> H, I, rows 2-7
// ============================================================
function updateClaimData0703_0704(trustRows, wb20073, wb20074) {
  const results = {}; // row -> {H, I}
  for (const wb of [wb20073, wb20074]) {
    if (!wb) continue;
    const ws = wb.Sheets[wb.SheetNames[0]];
    const aoa = sheetToAOA(ws);
    for (let r = 1; r <= 6; r++) { // rows 2-7 (0-indexed 1-6)
      const row = aoa[r] || [];
      const cusip = row[9]; // col J (0-indexed 9)
      if (cusip === null || cusip === undefined || String(cusip).trim() === "") continue;
      const key = String(cusip).trim();
      const auctionInterest = row[10]; // K
      const totalClaim = row[14]; // O
      const sorted = trustRows.slice().sort((a, b) => a.row - b.row);
      for (const t of sorted) {
        if (String(t.cusip || "").trim().toUpperCase() === key.toUpperCase()) {
          if (!(t.row in results)) results[t.row] = { H: parseAmount(auctionInterest), I: parseAmount(totalClaim) };
          break;
        }
      }
    }
  }
  return results;
}

// ============================================================
// 3) UpdateTrustData — Trustee Reports (*.XLS) -> S,T,W,X,Y,AC,AD,AI,AK
// ============================================================
function updateTrustData(trustRows, trusteeWorkbooks) {
  // trusteeWorkbooks: array of {name, wb}
  const results = {};
  let reportCount = 0;
  for (const { wb } of trusteeWorkbooks) {
    const ws = wb.Sheets[wb.SheetNames[0]];
    const aoa = sheetToAOA(ws);
    let reportRow = -1;
    for (let r = 0; r < aoa.length; r++) {
      const v = (aoa[r] || [])[0];
      if (v !== null && v !== undefined && String(v).trim() === "Certificate Payment Report") { reportRow = r; break; }
    }
    if (reportRow < 0) continue;
    const trustName = String(((aoa[reportRow + 1] || [])[0]) || "").trim();
    reportCount++;
    // Excel's Columns.Find (no MatchCase:=True in the source macro) is case-insensitive
    const matches = trustRows.filter((t) => t.name.toUpperCase() === trustName.toUpperCase());
    for (const t of matches) {
      const cls = t.cls;
      let dblOwnedBondReceipts = 0, dblOwnedBondClaimPayments = 0;
      const out = results[t.row] || {};
      for (let r = 0; r < aoa.length; r++) {
        const row = aoa[r] || [];
        const label = row[0] !== null && row[0] !== undefined ? String(row[0]).trim() : "";
        const valD = () => row[3]; // col D
        if (label === "Owned Bond Receipts") dblOwnedBondReceipts += parseAmount(valD());
        else if (label === "Owned Bond Claim Payments") dblOwnedBondClaimPayments += parseAmount(valD());
        else if (label === "Class 1 Owned Bond Receipts" && cls === "Class 1-I") dblOwnedBondReceipts += parseAmount(valD());
        else if (label === "Class 2 Owned Bond Receipts" && cls === "Class 2-I, 2-O") dblOwnedBondReceipts += parseAmount(valD());
        else if (label === "Class 1 Owned Bond Claim Receipts" && cls === "Class 1-I") { dblOwnedBondClaimPayments += parseAmount(valD()); dblOwnedBondReceipts += parseAmount(valD()); }
        else if (label === "Class 2 Owned Bond Claim Receipts" && cls === "Class 2-I, 2-O") { dblOwnedBondClaimPayments += parseAmount(valD()); dblOwnedBondReceipts += parseAmount(valD()); }
        else if (label === "Total Due Period Interest Earned") out.W = parseAmount(valD());
        else if (label === "Trustee Expenses (per Section 5.01(a)(i))") out.X = parseAmount(valD());
        else if (label === "Trustee Expenses (per Section 5.01(a)(i)(A)(1))") out.X = parseAmount(valD());
        else if (label === "Trustee Related Fees (per Section 5.01(a)(i))") out.X = parseAmount(valD());
        else if (label === "Class O Trust-Related Fees (per Section 5.01(a)(i)(A)(1))") out.X = parseAmount(valD());
        else if (label === "Class I Trust-Related Fees (per Section 5.01(a)(ii)(A))") out.Y = parseAmount(valD());
        else if (label === "Class 1-O  Trustee Fees (per Section 5.01(a)(i)(A)(1))" && cls === "Class 1-I") out.X = parseAmount(valD());
        else if (label === "Class 2-O  Trustee Fees & Losses (per Section 5.01(a)(iii)(A))" && cls === "Class 2-I, 2-O") out.X = parseAmount(valD());
        else if (label === "Class 1-I  Trustee Fees & Losses (per Section 5.01(a)(ii)(A))" && cls === "Class 1-I") out.Y = parseAmount(valD());
        else if (label === "Class 2-I  Trustee Fees & Losses (per Section 5.01(a)(iv)(A))" && cls === "Class 2-I, 2-O") out.Y = parseAmount(valD());
        else if (label === "Class O-1 Distribution (per Section 5.01(a)(i)(B))") out.AC = parseAmount(valD());
        else if (label === "Class O-RR Distribution (per Section 5.01(a)(i)(B))") out.AD = parseAmount(valD());
        else if (label === "Standing Sell Order Bond Interest Receipts") out.AI = parseAmount(valD());
        else if (label === "Class I Distribution (per Section 5.01(a)(ii)(B) and 5.01(b))" || label === "Class I Distribution (per Section 5.01(a)(ii)(B))") out.AK = parseAmount(valD());
        else if (label === "Class I Distribution (per Section 5.01(a)(ii))") out.AK = (out.AK || 0) + parseAmount(valD());
        else if (label === "Class I Distribution (per Section 5.01(b))") out.AK = (out.AK || 0) + parseAmount(valD());
        else if (label === "Class 1-I Owned Bond Claim Payments" && cls === "Class 1-I") out.AK = (out.AK || 0) + parseAmount(valD());
        else if (label === "Class 2-I Owned Bond Claim Payments" && cls === "Class 2-I, 2-O") out.AK = (out.AK || 0) + parseAmount(valD());
      }
      out.S = dblOwnedBondReceipts;
      out.T = dblOwnedBondClaimPayments;
      results[t.row] = out;
    }
  }
  return { results, reportCount };
}

// ============================================================
// 4) MapKeysAndValues — Recoveries file -> AR, AV, AW, matched against AU key text (3-pass)
// ============================================================
function parseRecoveriesRows(wb, isCSVText) {
  // returns {header:[...], rows:[[...]]}
  let aoa;
  if (isCSVText !== undefined) {
    // simple CSV parse (handles quoted fields)
    aoa = parseCSV(isCSVText);
  } else {
    const ws = wb.Sheets[wb.SheetNames[0]];
    aoa = sheetToAOA(ws);
  }
  const header = aoa[0] || [];
  const rows = aoa.slice(1).filter((r) => r && r.length);
  return { header, rows };
}

function parseCSV(text) {
  // minimal RFC4180 CSV parser
  const rows = [];
  let row = [], field = "", inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (inQuotes) {
      if (c === '"') {
        if (text[i + 1] === '"') { field += '"'; i++; } else { inQuotes = false; }
      } else field += c;
    } else {
      if (c === '"') inQuotes = true;
      else if (c === ",") { row.push(field); field = ""; }
      else if (c === "\n") { row.push(field); rows.push(row); row = []; field = ""; }
      else if (c === "\r") { /* skip */ }
      else field += c;
    }
  }
  if (field.length || row.length) { row.push(field); rows.push(row); }
  // strip BOM from first cell
  if (rows.length && rows[0].length) rows[0][0] = rows[0][0].replace(/^﻿/, "");
  return rows;
}

function mapKeysAndValues(trustRows, recoveries, aqLookup) {
  const { header, rows } = recoveries;
  const descCol = header.indexOf("DESCRIPTION");
  const amtCol = header.indexOf("AMOUNT");
  const acctCol = header.indexOf("ACCOUNT NUMBER");
  const results = {};
  const usedIdx = {};
  const sorted = trustRows.slice().sort((a, b) => a.row - b.row);
  for (const t of sorted) {
    // VBA compares `keyCell.value <> ""` and does InStr(..., CStr(keyCell.value), ...)
    // on the RAW cell value -- no Trim() -- so a trailing/leading space in the AU
    // key is part of the search string. Preserve that exactly: trimming here would
    // make pass 1 succeed in cases where the real macro's pass 1 fails (and falls
    // through to the exact/rounded-amount passes instead).
    const key = t.auKey !== null && t.auKey !== undefined ? String(t.auKey) : "";
    if (key === "") continue;
    let found = false;
    // pass 1: partial text match
    for (let idx = 0; idx < rows.length; idx++) {
      const row = rows[idx];
      const desc = descCol >= 0 ? row[descCol] || "" : "";
      if (String(desc).toUpperCase().includes(key.toUpperCase())) {
        if (!(idx in usedIdx)) {
          const amt = amtCol >= 0 ? row[amtCol] : null;
          const acct = acctCol >= 0 ? row[acctCol] : null;
          results[t.row] = { AR: amt !== null && amt !== "" && amt !== undefined ? parseAmount(amt) : null, AV: `Mapped by key in row ${idx + 2}`, AW: acct };
          usedIdx[idx] = t.row;
          found = true;
          break;
        }
      }
    }
    if (found) continue;
    // pass 2: exact amount match against AQ (Expected Amount)
    const expected = aqLookup[t.row];
    if (expected !== undefined && expected !== null) {
      for (let idx = 0; idx < rows.length; idx++) {
        const row = rows[idx];
        const amt = amtCol >= 0 ? row[amtCol] : null;
        if (amt === null || amt === "" || amt === undefined) continue;
        const amtV = parseAmount(amt);
        if (Math.abs(amtV - Number(expected)) < 1e-9) {
          if (!(idx in usedIdx)) {
            const acct = acctCol >= 0 ? row[acctCol] : null;
            results[t.row] = { AR: amtV, AV: `Mapped by exact amount in row ${idx + 2}`, AW: acct };
            usedIdx[idx] = t.row;
            found = true;
            break;
          }
        }
      }
    }
    if (found) continue;
    // pass 3: rounded amount match
    if (expected !== undefined && expected !== null) {
      for (let idx = 0; idx < rows.length; idx++) {
        const row = rows[idx];
        const amt = amtCol >= 0 ? row[amtCol] : null;
        if (amt === null || amt === "" || amt === undefined) continue;
        const amtV = parseAmount(amt);
        if (Math.round(amtV * 100) / 100 === Math.round(Number(expected) * 100) / 100) {
          if (!(idx in usedIdx)) {
            const acct = acctCol >= 0 ? row[acctCol] : null;
            results[t.row] = { AR: amtV, AV: `Mapped by rounded amount in row ${idx + 2}`, AW: acct };
            usedIdx[idx] = t.row;
            found = true;
            break;
          }
        }
      }
    }
  }
  return results;
}

// ---- AQ ("Expected Amount") lookup, needed to feed mapKeysAndValues' pass 2/3 ----
// Real formula differs by trust class:
//   plain "Class I" row:        AQ{row}   = AK{row}
//   "Class 1-I" row (paired with a "Class 2-I, 2-O" row immediately below it):
//     AF{row}   = T{row}-Y{row};                              AN{row}=AF{row};   AM{row}=0
//     AF{row+1} = T{row+1}-Y{row+1};
//     Z{row+1}  = S{row+1}-T{row+1}-X{row+1}+W{row+1}-AI{row+1}
//     AM{row+1} = AF{row+1}+Z{row+1};                          AN{row+1}=0
//     AQ{row}   = SUM(AM{row}:AN{row+1}) = AM{row}+AN{row}+AM{row+1}+AN{row+1}
//               = (T{row}-Y{row}) + (T{row+1}-Y{row+1}) + (S{row+1}-T{row+1}-X{row+1}+W{row+1}-AI{row+1})
function buildAqLookup(trustRows, td) {
  const aqLookup = {};
  const byRow = {};
  for (const t of trustRows) byRow[t.row] = t;
  for (const t of trustRows) {
    const r = t.row;
    const cur = (td && td[r]) || {};
    if (t.cls === "Class 1-I") {
      const sib = byRow[r + 1];
      const next = (sib && td && td[r + 1]) || {};
      const T = cur.T || 0, Y = cur.Y || 0;
      const T1 = next.T || 0, Y1 = next.Y || 0, S1 = next.S || 0, X1 = next.X || 0, W1 = next.W || 0, AI1 = next.AI || 0;
      aqLookup[r] = (T - Y) + (T1 - Y1) + (S1 - T1 - X1 + W1 - AI1);
    } else if (cur.AK !== undefined) {
      aqLookup[r] = cur.AK;
    }
  }
  return aqLookup;
}

// ============================================================
// 0b) Note Interest Rates (Master Trust "P&I Paid" column H, rows 8/14/19/24) —
// parsed from the trustee-servicer PDF's "11. Note Interest Rates" table
// (e.g. "ncm1_July_2026.pdf"). Not covered by any of the 5 VBA macros — this was
// previously a manual step where someone read the latest period's Interest
// Payment per AR-tranche off the PDF and typed it into the leader row of each
// CUSIP group (the other rows in the group already carry a "=H{row above}"
// formula, inherited automatically when we clone the previous month's tab).
// ============================================================

// `lines`: array of text lines in reading order (see extractPdfLines in the UI
// layer, which reconstructs them from pdf.js getTextContent() items). Each data
// row looks like: "AR-13 63543NAN1 ARN 7.2420% 5/14/2026 6/10/2026 2 8 $ 2 29,724.06"
// — PDF text extraction can insert stray spaces inside numbers (kerned/justified
// table columns), so amounts are matched by their comma-grouped decimal shape
// after stripping all whitespace, not by column position.
function extractNoteInterestRates(lines, periodEndDate) {
  // The section title ("11. Note Interest Rates") can land anywhere on its
  // reconstructed line (PDF text-layer reading order doesn't always put a
  // section header textbox first), so match on the phrase, not line-start.
  //
  // The table lists every interest-accrual period the report currently has
  // on file for each CUSIP, not just the one relevant to this distribution
  // -- a CUSIP can have a row whose end date lands ON or AFTER the current
  // distribution's period end (B3 on the sheet). That row's interest hasn't
  // actually been remitted/reflected in the trustee's "actual" figures yet,
  // so picking it (as "just take the latest end date, full stop" used to
  // do) silently pulls in next period's number and breaks the Calculated-
  // vs-Actual "Check" columns (confirmed against real Aug 2026 data: CUSIPs
  // 63543NAQ4 and 63543NAR2 both had a same-or-later-than-period-end row
  // that, once picked, mismatched the trustee-reported actual receipts by
  // hundreds to tens of thousands of dollars -- while the row whose period
  // had actually closed before the distribution end matched the actual
  // figure to within a cent). So: only consider rows whose accrual period
  // has fully closed -- end date strictly before periodEndDate -- when a
  // cutoff is supplied; falls back to the unbounded "latest of all rows"
  // behavior only when no cutoff is given (e.g. ad hoc/manual inspection).
  const startIdx = lines.findIndex((l) => /Note Interest Rates/.test(l));
  if (startIdx < 0) return {};
  let endIdx = lines.findIndex((l, i) => i > startIdx && /^12\./.test(l.trim()));
  if (endIdx < 0) endIdx = lines.length;
  const rowRe = /^(AR-\d+)\s+(\S+)\s+\S+\s+[\d.]+%\s+(\d{1,2}\/\d{1,2}\/\d{4})\s+(\d{1,2}\/\d{1,2}\/\d{4})\s+(.*)$/;
  const amtRe = /(\d{1,3}(?:,\d{3})+\.\d{2})\s*$/;
  const latest = {}; // cusip -> {endDate: Date, amount}
  for (let i = startIdx; i < endIdx; i++) {
    const line = (lines[i] || "").trim();
    const m = rowRe.exec(line);
    if (!m) continue;
    const [, , cusip, , endStr, rest] = m;
    const restNoSpace = rest.replace(/\s+/g, "").replace(/\$/g, "");
    const am = amtRe.exec(restNoSpace);
    if (!am) continue;
    const amount = parseFloat(am[1].replace(/,/g, ""));
    const parts = endStr.split("/").map(Number);
    const endDate = new Date(Date.UTC(parts[2], parts[0] - 1, parts[1]));
    if (periodEndDate && !(endDate < periodEndDate)) continue;
    const prev = latest[cusip];
    if (!prev || endDate > prev.endDate) latest[cusip] = { endDate, amount };
  }
  const result = {};
  for (const cusip in latest) result[cusip] = latest[cusip].amount;
  return result;
}

// cusipToAmount: {cusip -> latest Interest Payment}, from extractNoteInterestRates.
// Writes only to the FIRST (lowest-row) trustRow per CUSIP group — matching how
// the template already carries "=H{row above}" formulas for the rest of the
// group, exactly mirroring updateClaimsMasterTrust's/updateClaimData0703_0704's
// first-match-only semantics.
function updateMasterTrustInterestPayments(trustRows, cusipToAmount) {
  const results = {};
  const sorted = trustRows.slice().sort((a, b) => a.row - b.row);
  for (const cusip in cusipToAmount) {
    for (const t of sorted) {
      if (String(t.cusip || "").trim().toUpperCase() === cusip.toUpperCase()) {
        results[t.row] = cusipToAmount[cusip];
        break;
      }
    }
  }
  return results;
}

// ============================================================
// 5) FillNegativeClaimProcessing — Class I / Class 1-I rows -> the
// "NegativeClaimProcessing" named range: {Policy Number, (blank), Month,
// Amount, Trust Name}. Per the VBA (FillNegativeClaimProcessing): Amount is
// column AO ("Negative Claims Entries") = `=-AN{row}`, and AF{row} is always
// `=T{row}-Y{row}`. For most rows AN{row}=`=AF{row}` directly, so Amount
// reduces to `Y - T` (verified: AO8 = -788.96 = Y8(0) - T8(788.96)).
//
// BUT a handful of rows (one per CUSIP-sharing group, the "IX"-named trust
// in each group in july.xlsm) instead have AN{row}=`=AH{row}` where
// AH{row}=`=AF{row}*AA{row}/SUM(AA{row}:AB{row})` -- a proportional split of
// the same CUSIP's negative claim between "Class O-1 Units" (AA) and "Class
// O-RR Units" (AB), so the full claim isn't double-counted across every
// trust that guarantees that tranche. AA/AB are static per-row unit counts
// (no formula, unchanged across every month checked) -- not something the
// monthly compute derives, so they're read directly off the same source
// worksheet `buildNewMonthSheet` carries forward from (`ws`/`prevWs`).
// Verified exactly against real July ground truth for all 48 rows,
// including all 14 split rows (e.g. row 12 "...IX NCMT Class 2003-AR-13...":
// AA=63, AB=5, AF=9073.039443772672 -> AH=8405.904190554094 -> AO=-8405.90,
// matching the live "Nevative Claim Processing" sheet to the penny).
//
// T/Y come from the trustee-report step (`updateTrustData`'s `td`), so this
// can run as soon as td is available -- it doesn't need recoveries.
// `periodEndSerial` is the same Excel-serial value written to the new tab's
// B3 ("Distribution End Period"), matching the VBA's
// `targetSheet.Cells(3, 2).value`.
// ============================================================
function fillNegativeClaimProcessing(trustRows, td, periodEndSerial, ws) {
  // Reads a "literal number" cell for the AA/AB split ratio, refusing a
  // formula cell's stale/absent cached value (SheetJS gives an unresolved
  // formula stub a placeholder v of 0 -- reading that as a real "0" silently
  // zeroes out the split instead of skipping it). The one exception is AA's
  // own recurring `=100-AB<row>` pattern (verified against real ground
  // truth: e.g. AA51 in july.xlsm is exactly this formula, evaluating to
  // 94.99866724653133) -- AB in that row is always a plain literal, so this
  // is resolved directly rather than falling back to an unsplit amount.
  function literalNum(cell, row, col) {
    if (!cell) return undefined;
    if (!cell.f) return typeof cell.v === "number" ? cell.v : undefined;
    if (col === "AA") {
      const m = /^100-AB(\d+)$/i.exec(String(cell.f).replace(/\s+/g, ""));
      if (m && Number(m[1]) === row) {
        const abCell = ws["AB" + row];
        if (abCell && !abCell.f && typeof abCell.v === "number") return 100 - abCell.v;
      }
    }
    return undefined; // an unrecognized formula with no reliable cached value
  }

  const out = [];
  for (const t of trustRows) {
    if (t.cls === "Class I" || t.cls === "Class 1-I") {
      const cur = (td && td[t.row]) || {};
      const T = cur.T || 0, Y = cur.Y || 0;
      const AF = T - Y;
      let AN = AF;
      if (ws) {
        const AA = literalNum(ws["AA" + t.row], t.row, "AA");
        const AB = literalNum(ws["AB" + t.row], t.row, "AB");
        if (AA !== undefined && AB !== undefined && AA + AB !== 0) {
          AN = AF * AA / (AA + AB);
        }
      }
      out.push({ policy: t.policy, periodEnd: periodEndSerial, amount: -AN, name: t.name });
    }
  }
  return out;
}

// ============================================================
// Tab builder — clone the previous month's tab structure (values+formulas+number
// formats) into a fresh standalone workbook, then overlay the freshly computed
// cells. Formulas/reference data that aren't targeted by any routine are carried
// over verbatim (byte-identical formula text), since those columns are static
// month-to-month (validated against real June->July data).
// ============================================================
const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30); // Excel serial 0 = 1899-12-30 (handles the 1900 leap-year quirk)
function dateToExcelSerial(y, m, d) {
  return Math.round((Date.UTC(y, m - 1, d) - EXCEL_EPOCH_MS) / 86400000);
}

const TARGET_COLS = { // column letter -> which computed-value source it comes from
  H: "cd", I: "cd_or_mt", // I can come from either UpdateClaimData or UpdateClaimsMasterTrust depending on row
  S: "td", T: "td", W: "td", X: "td", Y: "td", AC: "td", AD: "td", AI: "td", AK: "td",
  AR: "rk", AV: "rk", AW: "rk",
};

function buildNewMonthSheet(prevWs, prevSheetName, newSheetName, trustRows, computed, periodStart, periodEnd) {
  // computed: {mt, cd, td, rk, pdfH} — outputs of the routines, keyed by row
  const { mt, cd, td, rk, pdfH } = computed;
  const newWs = {};
  const range = XLSX.utils.decode_range(prevWs["!ref"]);
  for (let R = range.s.r; R <= range.e.r; R++) {
    for (let C = range.s.c; C <= range.e.c; C++) {
      const addr = XLSX.utils.encode_cell({ r: R, c: C });
      const src = prevWs[addr];
      if (!src) continue;
      // deep-ish copy of the cell (value/formula/format) — formulas referencing this
      // sheet by name (e.g. ='Aug 2026'!...) aren't used anywhere in-sheet, so a plain copy is safe
      newWs[addr] = Object.assign({}, src);
    }
  }
  newWs["!ref"] = prevWs["!ref"];
  if (prevWs["!merges"]) newWs["!merges"] = prevWs["!merges"].map((m) => Object.assign({}, m));
  if (prevWs["!cols"]) newWs["!cols"] = prevWs["!cols"];
  if (prevWs["!rows"]) newWs["!rows"] = prevWs["!rows"];

  function setNum(addr, value, fallbackFmt) {
    const existing = newWs[addr] || {};
    newWs[addr] = { t: "n", v: value, z: existing.z || fallbackFmt };
  }
  function setText(addr, value) {
    const existing = newWs[addr] || {};
    newWs[addr] = { t: "s", v: value === null || value === undefined ? "" : String(value), z: existing.z };
  }

  // period dates. A5 holds the 1st of the new tab's own month (e.g. "Jul 2026"'s
  // A5 = 7/1/2026) -- distinct from B2/B3, which are the trustee collection-period
  // boundaries (25th-to-25th) and lag a month behind the tab's own label.
  setNum("A5", dateToExcelSerial(periodEnd.y, periodEnd.m, 1), "m/d/yyyy");
  setNum("B2", dateToExcelSerial(periodStart.y, periodStart.m, periodStart.d), "m/d/yy");
  setNum("B3", dateToExcelSerial(periodEnd.y, periodEnd.m, periodEnd.d), "m/d/yy");

  // Running-total chain fix: several row-83 cells (I, J, AO — "Grand Total" style cells)
  // hold formulas like =I81+'Jun 2026'!I83 that chain to the immediately preceding month.
  // Since we copied this whole sheet from prevSheetName's tab, ANY formula referencing a
  // quoted "Month YYYY" sheet name was pointing at *that* tab's own predecessor — after
  // copying forward one month, it must now point at prevSheetName itself. Fix generically
  // (not just I83) so this holds even if more such chain cells are added later.
  const monthSheetRef = /'([A-Za-z]+ \d{4})'!/g;
  for (const addr in newWs) {
    const cell = newWs[addr];
    if (cell && typeof cell.f === "string") {
      if (monthSheetRef.test(cell.f)) {
        cell.f = cell.f.replace(monthSheetRef, `'${prevSheetName}'!`);
      }
      monthSheetRef.lastIndex = 0;
      // Every formula cell (not just ones referencing the prior month) was copied
      // from the previous month's tab, so its cached value reflects LAST month's
      // inputs (e.g. per-group subtotal SUM()s over the trust rows we're about to
      // overwrite). Strip the stale cache on all of them so nothing shows a wrong
      // number before Excel recalculates on open (which happens automatically
      // under the workbook's default automatic-calculation mode).
      delete cell.v;
      delete cell.w; // cached formatted-display string, also now stale
    }
  }

  // Blank every leaf-level target cell FIRST, before overlaying computed values.
  // Without this, a column whose input wasn't provided this run (recoveries is
  // routinely 2-3 days behind everything else; any other input could be skipped
  // too) would silently keep showing LAST month's unrelated number, since the
  // whole sheet was cloned from last month's tab -- easy to mistake for "already
  // computed." A cell only gets blanked when it was a plain literal in the
  // template; a cell that was a formula (e.g. a Master Trust group's non-leader
  // row, H9="=H8") is left alone so its chain to the row above still resolves
  // once the leader row gets its real value.
  const BLANK_COLS = ["H", "I", "S", "T", "W", "X", "Y", "AC", "AD", "AI", "AK", "AR", "AV", "AW"];
  function blank(addr) {
    const src = prevWs[addr];
    if (src && typeof src.f === "string") return; // formula-chained cell -- leave it be
    const existing = newWs[addr] || {};
    newWs[addr] = { t: "z", z: existing.z };
  }
  for (const t of trustRows) {
    const r = t.row;
    for (const c of BLANK_COLS) blank(`${c}${r}`);
  }

  for (const t of trustRows) {
    const r = t.row;
    if (mt && mt[r] !== undefined) setNum(`I${r}`, mt[r]);
    if (pdfH && pdfH[r] !== undefined) setNum(`H${r}`, pdfH[r]);
    if (cd && cd[r] !== undefined) {
      setNum(`H${r}`, cd[r].H);
      setNum(`I${r}`, cd[r].I);
    }
    if (td && td[r]) {
      for (const c of ["S", "T", "W", "X", "Y", "AC", "AD", "AI", "AK"]) {
        if (td[r][c] !== undefined) setNum(`${c}${r}`, td[r][c]);
      }
    }
    if (rk && rk[r]) {
      if (rk[r].AR !== null && rk[r].AR !== undefined) setNum(`AR${r}`, rk[r].AR);
      if (rk[r].AV !== undefined) setText(`AV${r}`, rk[r].AV);
      if (rk[r].AW !== undefined && rk[r].AW !== null) {
        // account numbers are long digit strings -- keep as text to avoid float precision loss / sci notation
        const existing = newWs[`AW${r}`] || {};
        newWs[`AW${r}`] = { t: "n", v: Number(rk[r].AW), z: existing.z };
      }
    }
  }
  return newWs;
}

// ============================================================
// Phase 2 — Add Recoveries. Run a few days after the new month's tab has
// already been built (buildNewMonthSheet above) and merged into the real
// master workbook, once the trustee's recoveries file is finally available.
// Patches ONLY AR/AV/AW on an EXISTING tab -- everything else on the sheet is
// left untouched, since it's already correct.
// ============================================================

// Pulls the S/T/W/X/Y/AI/AK figures needed by buildAqLookup straight off an
// already-computed tab (no need to re-parse trustee reports).
function readTdFromSheet(ws, trustRows) {
  const results = {};
  for (const t of trustRows) {
    const r = t.row;
    const get = (col) => { const c = ws[`${col}${r}`]; return c ? c.v : undefined; };
    results[r] = { S: get("S"), T: get("T"), W: get("W"), X: get("X"), Y: get("Y"), AI: get("AI"), AK: get("AK") };
  }
  return results;
}

function applyRecoveriesToSheet(ws, trustRows, rk) {
  const newWs = {};
  const range = XLSX.utils.decode_range(ws["!ref"]);
  for (let R = range.s.r; R <= range.e.r; R++) {
    for (let C = range.s.c; C <= range.e.c; C++) {
      const addr = XLSX.utils.encode_cell({ r: R, c: C });
      const src = ws[addr];
      if (!src) continue;
      newWs[addr] = Object.assign({}, src);
    }
  }
  newWs["!ref"] = ws["!ref"];
  if (ws["!merges"]) newWs["!merges"] = ws["!merges"].map((m) => Object.assign({}, m));
  if (ws["!cols"]) newWs["!cols"] = ws["!cols"];
  if (ws["!rows"]) newWs["!rows"] = ws["!rows"];

  function setNum(addr, value) {
    const existing = newWs[addr] || {};
    newWs[addr] = { t: "n", v: value, z: existing.z };
  }
  function setText(addr, value) {
    const existing = newWs[addr] || {};
    newWs[addr] = { t: "s", v: value === null || value === undefined ? "" : String(value), z: existing.z };
  }
  function blank(addr) {
    const src = ws[addr];
    if (src && typeof src.f === "string") return;
    const existing = newWs[addr] || {};
    newWs[addr] = { t: "z", z: existing.z };
  }

  for (const t of trustRows) {
    const r = t.row;
    if (!t.auKey) continue; // rows with no AU key never get a recovery match
    const rr = rk && rk[r];
    if (rr) {
      if (rr.AR !== null && rr.AR !== undefined) setNum(`AR${r}`, rr.AR);
      if (rr.AV !== undefined) setText(`AV${r}`, rr.AV);
      if (rr.AW !== undefined && rr.AW !== null) {
        const existing = newWs[`AW${r}`] || {};
        newWs[`AW${r}`] = { t: "n", v: Number(rr.AW), z: existing.z };
      }
    } else {
      blank(`AR${r}`); blank(`AV${r}`); blank(`AW${r}`);
    }
  }

  // AS (=ROUND(AR-AQ,0)) and any AR subtotal rows depend on AR -- clear their
  // stale cache so Excel recalculates them once it opens the patched tab.
  for (const addr in newWs) {
    const cell = newWs[addr];
    if (cell && typeof cell.f === "string") { delete cell.v; delete cell.w; }
  }
  return newWs;
}

var __claimsEngineExports = {
  parseAmount: parseAmount, normalizeHeader: normalizeHeader, sheetToAOA: sheetToAOA,
  updateClaimsMasterTrust: updateClaimsMasterTrust, updateClaimData0703_0704: updateClaimData0703_0704, updateTrustData: updateTrustData,
  mapKeysAndValues: mapKeysAndValues, parseRecoveriesRows: parseRecoveriesRows, parseCSV: parseCSV, fillNegativeClaimProcessing: fillNegativeClaimProcessing,
  extractNoteInterestRates: extractNoteInterestRates, updateMasterTrustInterestPayments: updateMasterTrustInterestPayments,
  buildAqLookup: buildAqLookup, buildNewMonthSheet: buildNewMonthSheet, dateToExcelSerial: dateToExcelSerial,
  readTdFromSheet: readTdFromSheet, applyRecoveriesToSheet: applyRecoveriesToSheet,
};
if (typeof module !== "undefined") {
  module.exports = __claimsEngineExports;
}
if (typeof window !== "undefined") {
  window.ClaimsEngine = __claimsEngineExports;
}
