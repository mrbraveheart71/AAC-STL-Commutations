---
name: "claims-commutation-apply-recoveries"
description: "Apply the recoveries/treasury data file to the current month's tab in Hartmut's \"Claims Commutation Check - Master.xlsm\" (Ambac Student Loan trusts) once it arrives -- always a separate, later step from the New Month build. Use this whenever the user asks to apply recoveries, add the treasury/recoveries data, or mentions the recoveries file has come in."
---

# Claims Commutation Check -- Apply Recoveries

The recoveries/treasury data always arrives *after* the month's tab has already been
built (that's the `claims-commutation-new-month-build` skill -- a separate step, run
separately). This skill applies that recoveries file to whatever month tab is currently
the latest one in the master, patching that sheet's cells in place -- no new tab is
created.

## The folder

Same OneDrive-synced folder as the New Month build:

```
Claims and Commutations Check/
  Claims Commutation Check - Master.xlsm   <- fixed name, canonical, always in place
  Inbox/                                    <- the recoveries file lands here whenever it arrives
  Archive/<Month YYYY>/                     <- consumed recoveries file + a run log + the Negative Claim Processing CSV, after a successful run
  Backups/                                  <- a timestamped pre-run copy of the master, before every write
```

The recoveries/treasury file is typically a `.csv` or an `.xlsx` with `Description` /
`Amount` columns, or has "recover" somewhere in its filename (the real one has looked like
`AAC Op Oth Ins and AAC Sec <acct numbers>_<MMDDYY>.csv`, a bank-statement export with
`TRAN TYPE` CR/DB rows). Known OneDrive path:
`C:\Users\H_Ott\OneDrive - Ambac Assurance Corp\AAC Risk Department - Documents\Structured Portfolio Mgmt\Student Loans\Claims and Commutations Check`.

## Why there is a patch step (multiple treasury credits per trust)

On a plain "Class I" row the sheet's Expected Amount is `AQ = AK + AD` (Class I distribution
plus the Class O redemption distribution in AD). Treasury pays those as TWO separate credits
(a main credit equal to AK and a smaller second credit equal to AD) -- seen in Sep 2026 for 14
Class V / Class IX trusts (second credits of $209 to $7,270). The `engine.js` port of the VBA
`MapKeysAndValues` maps only ONE credit per row (and its `aqLookup` carries AK only), so
Received (AR) comes up short of Expected (AQ) by AD and the Delta (AS) is non-zero. Fix it
permanently with the idempotent patch below, applied to the scratch copy of `engine.js` before
running the recoveries phase (the synced skill files on disk reset every session, so the
patch always has to be re-applied from this file).

## How to run it

This session's cloud sandbox does not have `device_bash` -- there is no way to run a
script directly on the user's PC. Instead:

1. **List the Inbox** with `device_list_dir` and confirm the recoveries file is actually
   there. Stale files from last month's build may still be sitting in Inbox (this session
   can't delete OneDrive files) -- ignore them; never stage them for this step. If something
   in Inbox looks like a *new* month's build input, tell the user and consider running the
   New Month build first.
2. **Stage ONLY the master workbook and the recoveries file** with `device_stage_files`
   (record the master's `mtimeMs` for the commit later).
3. **Copy into a fresh local scratch folder** (never operate on the staged uploads
   folder directly), matching this layout:
   ```
   <scratch>/Claims Commutation Check - Master.xlsm
   <scratch>/Inbox/<the recoveries file>
   <scratch>/Archive/
   <scratch>/Backups/
   <scratch>/scripts/   <- copy of this skill's scripts/ folder
   ```
4. **Install dependencies once per session** for `scripts/`: `npm install` inside the
   scratch `scripts/` folder (needs `jszip`, `xlsx`, `pdfjs-dist`; same versions as
   `scripts/package.json`).
5. **Apply the multi-credit patch to the scratch engine** -- create
   `<scratch>/scripts/patch_engine_multicredit.js` with EXACTLY this content, then run
   `node scripts/patch_engine_multicredit.js scripts/engine.js` (it is idempotent: a second
   run prints "already patched"; if it prints "anchor not found" the engine changed -- stop
   and tell the user rather than improvising):

```javascript
// Idempotent patch for the apply-recoveries copy of scripts/engine.js.
// WHY: a plain "Class I" row's true Expected Amount on the sheet is AQ = AK + AD (Class I distribution
// plus the Class O redemption distribution in AD), and treasury pays those as TWO separate credits.
// The VBA-faithful 3-pass MapKeysAndValues port maps only ONE credit per row (and its aqLookup carries
// AK only), so Received (AR) falls short of Expected (AQ) by AD and Delta (AS) is non-zero.
// WHAT: (1) readTdFromSheet also reads AD; (2) buildAqLookup stashes AD per row (non-enumerable, so the
// 3-pass matching is unchanged); (3) after the 3 passes, mapKeysAndValues adds ONE still-unused positive
// credit on the same account that equals the remaining shortfall (AK+AD-AR) within $0.02 to AR and
// appends "+ 2nd credit in row N (amt)" to AV. No candidate -> the delta stays visible; never guess.
const fs = require("fs");
const file = process.argv[2];
if (!file) { console.error("usage: node patch_engine_multicredit.js <path/to/engine.js>"); process.exit(1); }
let src = fs.readFileSync(file, "utf8");
if (src.includes("MULTI_CREDIT_TOPUP")) { console.log("engine.js already patched"); process.exit(0); }
function replaceOnce(from, to, label) {
  if (src.split(from).length !== 2) { console.error("anchor not found exactly once (" + label + ") - engine.js changed; patch by hand"); process.exit(2); }
  src = src.replace(from, () => to);
}
// (1) read AD from the sheet
replaceOnce('AI: get("AI"), AK: get("AK") };', 'AI: get("AI"), AK: get("AK"), AD: get("AD") };', "readTdFromSheet");
// (2) stash AD per row on the lookup (non-enumerable)
replaceOnce(
  "  const aqLookup = {};\n  const byRow = {};\n",
  '  const aqLookup = {};\n  Object.defineProperty(aqLookup, "__AD", { value: {}, enumerable: false });\n  const byRow = {};\n',
  "buildAqLookup head");
replaceOnce(
  "    } else if (cur.AK !== undefined) {\n      aqLookup[r] = cur.AK;\n    }",
  "    } else if (cur.AK !== undefined) {\n      aqLookup[r] = cur.AK;\n      if (typeof cur.AD === \"number\") aqLookup.__AD[r] = cur.AD;\n    }",
  "buildAqLookup body");
// (3) second-credit pass at the end of mapKeysAndValues
replaceOnce(
  "  }\n  return results;\n}\n\n// ---- AQ (\"Expected Amount\") lookup",
  `  }
  // MULTI_CREDIT_TOPUP: second-credit pass (see header of patch_engine_multicredit.js).
  const tranCol = header.indexOf("TRAN TYPE");
  for (const t of sorted) {
    const r = results[t.row];
    const ad = aqLookup.__AD ? aqLookup.__AD[t.row] : undefined;
    const ak = aqLookup[t.row];
    if (!r || r.AR === null || r.AR === undefined || ak === undefined || ak === null || !(ad >= 0.5)) continue;
    const gap = Number(ak) + Number(ad) - Number(r.AR);
    if (!(gap >= 0.5)) continue;
    for (let idx = 0; idx < rows.length; idx++) {
      if (idx in usedIdx) continue;
      const row = rows[idx];
      const amt = amtCol >= 0 ? row[amtCol] : null;
      if (amt === null || amt === "" || amt === undefined) continue;
      if (tranCol >= 0 && String(row[tranCol] || "").toUpperCase() === "DB") continue;
      const amtV = parseAmount(amt);
      if (!(amtV > 0) || Math.abs(amtV - gap) > 0.02) continue;
      if (String(acctCol >= 0 ? row[acctCol] : null) !== String(r.AW)) continue;
      r.AR = Math.round((Number(r.AR) + amtV) * 100) / 100;
      r.AV = r.AV + " + 2nd credit in row " + (idx + 2) + " (" + amtV.toFixed(2) + ")";
      usedIdx[idx] = t.row;
      break;
    }
  }
  return results;
}

// ---- AQ ("Expected Amount") lookup`,
  "mapKeysAndValues tail");
fs.writeFileSync(file, src);
console.log("patched", file);
```

6. **Run the recoveries phase only**:
   ```
   node scripts/process_month.js <scratch> --phase=recoveries
   ```
   Read the `RESULT_JSON:` line it prints. If `didPhase2` is `false`, either no
   recoveries file was found in Inbox, or it didn't classify as one -- stop and tell the
   user rather than guessing.
7. **Check the match rate** in the `"Recoveries"` entry of `statusRows` (e.g. "48/48
   keyed trust rows matched"). If it's not a full match, tell the user which rows were
   left unmatched before treating the run as done. Rows that took a second credit have an
   AV note like `Mapped by key in row 19 + 2nd credit in row 35 (209.08)`.
8. **Validate the output** before writing anything back to the real OneDrive file:
   a. Re-open the new `<scratch>/Claims Commutation Check - Master.xlsm` (SheetJS) and
      confirm the sheet count is unchanged, the VBA archive (`xl/vbaProject.bin`) is still
      present, and a zip-entry diff against the original master shows changes only to that
      one worksheet part (plus `[Content_Types].xml` / `xl/_rels/workbook.xml.rels` and the
      removed `xl/calcChain.xml` when applicable) -- nothing else.
   b. **Recalculate and prove every Delta ties.** Cached values are stripped from formula
      cells, so recalc a COPY with LibreOffice
      (`soffice --headless --convert-to xlsx --outdir out m.xlsm`, `m.xlsm` being a copy of
      the new master), then create `<scratch>/scripts/check_deltas.js` with EXACTLY the
      content below and run
      `node scripts/check_deltas.js out/m.xlsx "<Month YYYY>" "<scratch>/Archive/<Month YYYY>/<recoveries file>"`
      (the consumed recoveries CSV is moved into Archive by the run). Expected result:
      `rows not tied: 0` and sum AQ = sum AR (to the cent). Anything listed under NOT TIED
      or "Unmapped credits" must be reported to the user before you commit -- an unmapped
      credit is not necessarily wrong (bond interest, credits for other programs, etc.), but
      a large one deserves a call-out.

```javascript
// Usage: node check_deltas.js <recalculated.xlsx> "<Sheet label, e.g. Sep 2026>" [recoveries.csv]
// Run on a LibreOffice-recalculated copy (soffice --headless --convert-to xlsx). Prints every trust row whose
// Delta (AS) is non-zero or that has an expected amount but no Received amount, the AQ vs AR totals, and
// (if the CSV is given) every positive credit in the file that was NOT mapped to a row.
const fs = require("fs");
const XLSX = require("xlsx");
const wb = XLSX.read(fs.readFileSync(process.argv[2]), { type: "buffer" });
const ws = wb.Sheets[process.argv[3]];
const v = (a) => (ws[a] ? ws[a].v : undefined);
let bad = 0, sAQ = 0, sAR = 0; const used = new Set();
for (let r = 8; r <= 75; r++) {
  if (!v("A" + r)) continue;
  const aq = v("AQ" + r), ar = v("AR" + r), as = v("AS" + r);
  sAQ += +aq || 0; sAR += +ar || 0;
  const m = /row (\d+)/g; let x; const av = String(v("AV" + r) || "");
  while ((x = m.exec(av))) used.add(+x[1]);
  if ((typeof as === "number" && Math.abs(as) >= 1) || (typeof aq === "number" && Math.abs(aq) >= 1 && ar === undefined)) {
    bad++; console.log("NOT TIED  row", r, String(v("A" + r)).slice(0, 30), v("C" + r), "AQ", aq, "AR", ar, "AS", as);
  }
}
console.log("rows not tied:", bad, "| sum AQ", sAQ.toFixed(2), "| sum AR", sAR.toFixed(2));
if (process.argv[4]) {
  const text = fs.readFileSync(process.argv[4], "utf8");
  const rows = XLSX.utils.sheet_to_json(XLSX.read(text, { type: "string" }).Sheets.Sheet1, { header: 1, raw: false, defval: "" });
  const h = rows[0], amtI = h.indexOf("AMOUNT"), acI = h.indexOf("ACCOUNT NUMBER"), tI = h.indexOf("TRAN TYPE");
  console.log("Unmapped credits in the recoveries file (sheet row numbers as in the AV notes):");
  rows.forEach((row, i) => {
    const amt = parseFloat(String(row[amtI] || "").replace(/,/g, ""));
    if (!(amt > 0) || String(row[tI]).toUpperCase() === "DB") return;
    if (!used.has(i + 1)) console.log("  csv row", i + 1, "acct", row[acI], "amount", amt.toFixed(2));
  });
}
```

9. **Never write to the real OneDrive master without that validation passing.**
10. **Commit the results** with `SendUserFile` (to get file_uuids) then
    `device_commit_files`, writing:
    - the new master back to its original path (pass the `expectedMtimeMs` you recorded
      when staging it, so a newer edit by the user is never silently overwritten; if it is
      rejected because the user saved in Excel meanwhile, re-stage, diff, rebase the patch
      and retry),
    - the local backup file `process_month.js` wrote into `<scratch>/Backups/` to the
      real `Backups/` folder,
    - the consumed recoveries file plus the `run_log_*.txt` and the
      `Negative_Claim_Processing_*.csv` that `process_month.js` wrote into
      `<scratch>/Archive/<Month>/`, to the real `Archive/<Month>/` folder.
11. **Refresh the history viewer** (standing instruction: any master change republishes it)
    with the `claims-commutation-history-viewer` skill.
12. **This session cannot delete files on the user's OneDrive.** The consumed recoveries
    file is now archived (copied) into `Archive/<Month>/`, but it is still sitting in the
    real `Inbox/` too. Tell the user plainly which files they should delete or move out of
    `Inbox/` before the next run.

## Safety rules (do not skip these)

- Never write to the real master workbook without first validating a locally-built copy.
- Always back up the pre-run master before overwriting it, and make sure that backup
  actually gets committed to the real `Backups/` folder too.
- If the recoveries file doesn't classify automatically or the match rate looks off,
  stop and ask rather than guessing at a fix.
- The second-credit pass only ever adds ONE unused, same-account credit that closes the
  remaining shortfall (AK + AD - AR) to within $0.02; if nothing fits, the delta stays
  visible. Do not force a tie by hand-editing amounts.