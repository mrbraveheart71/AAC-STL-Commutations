// Automated monthly pipeline -- the Node/CLI counterpart to the browser tool's
// New Month + Check Recoveries flow, but writing directly into the real
// master .xlsm (via XlsxStyleClone.insertSheetIntoWorkbook /
// patchSheetInPlace) instead of producing a standalone tab for manual
// Move-or-Copy. Reuses engine.js unchanged -- same computations, same
// validated logic, just orchestrated from local files instead of a browser
// File API + DOM status list.
//
// Usage: node process_month.js <folder>
//   <folder> must contain:
//     - "Claims Commutation Check - Master.xlsm"  (fixed name, canonical)
//     - "Inbox/"                                   (this run's input files)
//   and have (or will get) "Archive/" and "Backups/" subfolders.
//
// Prints a single JSON summary line to stdout prefixed "RESULT_JSON:" so a
// caller can parse the outcome without scraping human-readable log lines.

global.JSZip = require("jszip");
global.XLSX = require("xlsx");
const ClaimsEngine = require("./engine.js");
const XlsxStyleClone = require("./xlsx_style_clone.js");
const pdfjsLib = require("pdfjs-dist/legacy/build/pdf.js");
const fs = require("fs");
const path = require("path");

const MASTER_NAME = "Claims Commutation Check - Master.xlsm";
const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

// ---------------------------------------------------------------
// small helpers (ported 1:1 from app.js / shared with the browser tool)
// ---------------------------------------------------------------
function parseMonthTabName(name) {
  const m = /^([A-Za-z]{3})[a-z]*\s+(\d{4})$/.exec((name || "").trim());
  if (!m) return null;
  const mi = MONTHS.indexOf(m[1].charAt(0).toUpperCase() + m[1].slice(1, 3).toLowerCase());
  if (mi < 0) return null;
  return { y: parseInt(m[2], 10), m: mi + 1, label: name };
}
function monthKey(p) { return p.y * 12 + (p.m - 1); }
function nextMonthLabel(p) {
  let y = p.y, m = p.m + 1;
  if (m > 12) { m = 1; y += 1; }
  return { y, m, label: MONTHS[m - 1] + " " + y };
}
function excelSerialToParts(serial) {
  const ms = Date.UTC(1899, 11, 30) + Math.round(serial) * 86400000;
  const d = new Date(ms);
  return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate() };
}
function cellVal(ws, addr) { const c = ws[addr]; return c ? c.v : undefined; }
function findLatestMonthSheet(wb) {
  let best = null;
  wb.SheetNames.forEach((name) => {
    const p = parseMonthTabName(name);
    if (!p) return;
    if (!best || monthKey(p) > monthKey(best)) best = p;
  });
  return best;
}
function readTrustRows(ws) {
  const trustRows = [];
  for (let r = 8; r <= 75; r++) {
    const name = cellVal(ws, "A" + r);
    if (name) {
      trustRows.push({
        row: r, name: String(name).trim(),
        cusip: cellVal(ws, "C" + r), policy: cellVal(ws, "D" + r),
        cls: cellVal(ws, "K" + r), auKey: cellVal(ws, "AU" + r),
      });
    }
  }
  return trustRows;
}

// ---------------------------------------------------------------
// batch file classification -- same rules as app.js's classifyByName /
// classifyByContent, just operating on a filename + a pre-read Buffer
// instead of a browser File object.
// ---------------------------------------------------------------
function classifyByName(filename) {
  const ext = (filename.toLowerCase().match(/\.[a-z0-9]+$/) || [""])[0];
  if (ext === ".pdf") return { slot: "pdf", note: "by file type" };
  if (ext === ".zip") return { slot: "trustee", note: "zip archive" };
  if (ext === ".xls") return { slot: "trustee", note: "trustee report" };
  if (ext === ".csv") return { slot: "recoveries", note: "by file type" };
  if (ext === ".xlsx") {
    if (/2007[-_ ]?3/i.test(filename)) return { slot: "cs20073", note: 'matched "2007-3" in filename' };
    if (/2007[-_ ]?4/i.test(filename)) return { slot: "cs20074", note: 'matched "2007-4" in filename' };
    if (/0676|0900/.test(filename)) return { slot: "masterTrust", note: "matched policy number in filename" };
    if (/recover/i.test(filename)) return { slot: "recoveries", note: 'matched "recoveries" in filename' };
  }
  return null;
}
function classifyByContent(buf) {
  try {
    const wb = XLSX.read(buf, { type: "buffer" });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const aoa = ClaimsEngine.sheetToAOA(ws);
    const header0 = (aoa[0] || []).map((v) => String(v || "").toUpperCase());
    if (header0.indexOf("DESCRIPTION") >= 0 && header0.indexOf("AMOUNT") >= 0) {
      return { slot: "recoveries", note: "matched by column headers (please confirm)" };
    }
    for (let r = 0; r < Math.min(30, aoa.length); r++) {
      const row = aoa[r] || [];
      for (let c = 0; c < row.length; c++) {
        if (ClaimsEngine.normalizeHeader(row[c]).indexOf("CUSIP") >= 0) {
          return { slot: "masterTrust", note: "matched by CUSIP column (please confirm)" };
        }
      }
    }
  } catch (e) { /* not a workbook we can read -- leave unclassified */ }
  return null;
}

async function extractPdfLines(buf) {
  const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(buf) }).promise;
  const lines = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const content = await page.getTextContent();
    const items = content.items
      .map((it) => ({ str: it.str, x: it.transform[4], y: it.transform[5] }))
      .filter((it) => it.str && it.str.trim() !== "");
    items.sort((a, b) => b.y - a.y || a.x - b.x);
    let curY = null, curLine = [];
    const flush = () => { if (curLine.length) lines.push(curLine.map((it) => it.str).join(" ")); curLine = []; };
    for (const it of items) {
      if (curY === null || Math.abs(it.y - curY) > 2) { flush(); curY = it.y; }
      curLine.push(it);
    }
    flush();
  }
  return lines;
}

async function unzipTrustSheets(zipBuf) {
  const zip = await JSZip.loadAsync(zipBuf);
  const entries = Object.keys(zip.files).filter((n) => /\.xls$/i.test(n) && !zip.files[n].dir);
  const out = [];
  for (const name of entries) {
    const data = await zip.files[name].async("arraybuffer");
    out.push({ name, wb: XLSX.read(data, { type: "array" }) });
  }
  return out;
}

function bufToArrayBuffer(buf) {
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

function timestamp() {
  const d = new Date();
  const pad = (n) => String(n).padStart(2, "0");
  return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()) + "T" + pad(d.getHours()) + pad(d.getMinutes()) + pad(d.getSeconds());
}
function csvEscape(v) {
  const s = v === null || v === undefined ? "" : String(v);
  return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}
function fmtDateFromSerial(serial) {
  const p = excelSerialToParts(serial);
  return p.m + "/" + p.d + "/" + p.y;
}

// ---------------------------------------------------------------
// main
// ---------------------------------------------------------------
async function main(folder, phase) {
  phase = phase || "both"; // "build" | "recoveries" | "both"
  const doBuild = phase === "build" || phase === "both";
  const doRecoveries = phase === "recoveries" || phase === "both";
  const log = [];
  const say = (s) => { log.push(s); console.log(s); };

  const masterPath = path.join(folder, MASTER_NAME);
  if (!fs.existsSync(masterPath)) throw new Error("Master file not found: " + masterPath);
  const inboxDir = path.join(folder, "Inbox");
  const archiveDir = path.join(folder, "Archive");
  const backupsDir = path.join(folder, "Backups");
  [archiveDir, backupsDir].forEach((d) => { if (!fs.existsSync(d)) fs.mkdirSync(d, { recursive: true }); });

  const inboxFiles = fs.existsSync(inboxDir)
    ? fs.readdirSync(inboxDir).filter((f) => !fs.statSync(path.join(inboxDir, f)).isDirectory() && f.toLowerCase() !== "readme.md")
    : [];

  say("Inbox files (" + inboxFiles.length + "): " + inboxFiles.join(", "));

  const classified = [];
  for (const f of inboxFiles) {
    const full = path.join(inboxDir, f);
    let guess = classifyByName(f);
    if (!guess && /\.xlsx$/i.test(f)) guess = classifyByContent(fs.readFileSync(full));
    classified.push({ file: f, full, slot: guess ? guess.slot : null, note: guess ? guess.note : null, auto: !!guess });
  }
  classified.forEach((c) => say("  " + c.file + " -> " + (c.slot || "UNCLASSIFIED, needs manual review") + (c.note ? " (" + c.note + ")" : "")));
  const unclassified = classified.filter((c) => !c.slot);

  const byMulti = { trustee: [], masterTrust: [] };
  const bySingle = {};
  classified.forEach((c) => {
    if (!c.slot) return;
    if (c.slot === "trustee" || c.slot === "masterTrust") byMulti[c.slot].push(c);
    else bySingle[c.slot] = c;
  });

  const masterBuf = fs.readFileSync(masterPath);
  let wb = XLSX.read(masterBuf, { type: "buffer", bookVBA: true, cellFormula: true, cellNF: true, cellStyles: true });
  let latest = findLatestMonthSheet(wb);
  if (!latest) throw new Error('Could not find a month tab (expected e.g. "Jul 2026") in the master workbook.');
  say('Master workbook latest tab: "' + latest.label + '"');

  const next = nextMonthLabel(latest);
  const nextTabExists = wb.SheetNames.indexOf(next.label) >= 0;

  let currentBuf = masterBuf;
  let didPhase1 = false, didPhase2 = false;
  const statusRows = [];
  const consumedFiles = [];
  let negClaimRows = null;
  let negClaimSheetLabel = null;

  const hasAnyBuildInput = byMulti.trustee.length || byMulti.masterTrust.length || bySingle.cs20073 || bySingle.cs20074 || bySingle.pdf;

  if (!doBuild) {
    say("Phase = recoveries-only -- skipping the New Month build step.");
  } else if (nextTabExists) {
    say('"' + next.label + '" already exists in the master -- skipping the New Month build (already merged in a previous run).');
  } else if (!hasAnyBuildInput) {
    say("No New Month build inputs in Inbox (trustee reports / claim schedules / PDF) -- nothing to build yet.");
  } else {
    say('Building "' + next.label + '" from "' + latest.label + '"...');
    const ws = wb.Sheets[latest.label];
    const trustRows = readTrustRows(ws);

    let mt = null, cd = null, td = null, pdfH = null;
    const periodEnd = { y: next.y, m: next.m, d: 25 };
    const periodEndDate = new Date(Date.UTC(periodEnd.y, periodEnd.m - 1, periodEnd.d));

    // Every input source is wrapped so one bad/unreadable file (e.g. a
    // password-protected export) degrades to a clear "err" status for that
    // source alone -- rather than aborting the whole run -- and its file is
    // NOT marked consumed, so it stays in Inbox for the next attempt once
    // it's fixed.
    if (byMulti.masterTrust.length) {
      try {
        const mtWbs = byMulti.masterTrust.map((c) => XLSX.read(fs.readFileSync(c.full), { type: "buffer" }));
        mt = ClaimsEngine.updateClaimsMasterTrust(trustRows, mtWbs);
        statusRows.push({ title: "Master Trust claims (AB0676BE / AB0900BE)", status: "ok", detail: mtWbs.length + " file(s) read, " + Object.keys(mt).length + " trust rows updated" });
        byMulti.masterTrust.forEach((c) => consumedFiles.push(c.full));
      } catch (e) {
        statusRows.push({ title: "Master Trust claims (AB0676BE / AB0900BE)", status: "err", detail: byMulti.masterTrust.map((c) => c.file).join(", ") + " -- " + e.message + " (left in Inbox; those rows will keep last month's values this run)" });
      }
    } else {
      statusRows.push({ title: "Master Trust claims (AB0676BE / AB0900BE)", status: "skip", detail: "No file provided -- those rows will keep last month's values" });
    }

    if (bySingle.cs20073 || bySingle.cs20074) {
      try {
        const wb73 = bySingle.cs20073 ? XLSX.read(fs.readFileSync(bySingle.cs20073.full), { type: "buffer" }) : null;
        const wb74 = bySingle.cs20074 ? XLSX.read(fs.readFileSync(bySingle.cs20074.full), { type: "buffer" }) : null;
        cd = ClaimsEngine.updateClaimData0703_0704(trustRows, wb73, wb74);
        statusRows.push({ title: "2007-3 / 2007-4 claim schedule", status: "ok", detail: Object.keys(cd).length + " trust rows updated" });
        if (bySingle.cs20073) consumedFiles.push(bySingle.cs20073.full);
        if (bySingle.cs20074) consumedFiles.push(bySingle.cs20074.full);
      } catch (e) {
        statusRows.push({ title: "2007-3 / 2007-4 claim schedule", status: "err", detail: e.message + " (left in Inbox; those rows will keep last month's values this run)" });
      }
    } else {
      statusRows.push({ title: "2007-3 / 2007-4 claim schedule", status: "skip", detail: "No file provided -- those rows will keep last month's values" });
    }

    if (byMulti.trustee.length) {
      try {
        let trusteeWbs = [];
        for (const c of byMulti.trustee) {
          if (/\.zip$/i.test(c.file)) trusteeWbs = trusteeWbs.concat(await unzipTrustSheets(fs.readFileSync(c.full)));
          else trusteeWbs.push({ name: c.file, wb: XLSX.read(fs.readFileSync(c.full), { type: "buffer" }) });
        }
        const tdResult = ClaimsEngine.updateTrustData(trustRows, trusteeWbs);
        td = tdResult.results;
        const tdUnmatched = [];
        trustRows.forEach((t) => { if (!td[t.row]) tdUnmatched.push(t.name); });
        statusRows.push({
          title: "Trustee reports", status: tdUnmatched.length ? "warn" : "ok",
          detail: tdResult.reportCount + " report(s) read, " + Object.keys(td).length + "/" + trustRows.length + " trust rows matched" +
            (tdUnmatched.length ? " -- unmatched: " + tdUnmatched.slice(0, 6).join(", ") + (tdUnmatched.length > 6 ? " +" + (tdUnmatched.length - 6) + " more" : "") : ""),
        });
        byMulti.trustee.forEach((c) => consumedFiles.push(c.full));
      } catch (e) {
        statusRows.push({ title: "Trustee reports", status: "err", detail: e.message + " (left in Inbox)" });
      }
    } else {
      statusRows.push({ title: "Trustee reports", status: "skip", detail: "No files provided" });
    }

    if (bySingle.pdf) {
      try {
        const lines = await extractPdfLines(fs.readFileSync(bySingle.pdf.full));
        const cusipToAmount = ClaimsEngine.extractNoteInterestRates(lines, periodEndDate);
        pdfH = ClaimsEngine.updateMasterTrustInterestPayments(trustRows, cusipToAmount);
        const nFound = Object.keys(cusipToAmount).length;
        statusRows.push({ title: "Master Trust interest payments (PDF)", status: nFound ? "ok" : "warn", detail: nFound ? nFound + " CUSIP tranche(s) read, " + Object.keys(pdfH).length + " trust row(s) updated" : 'Couldn\'t find a "Note Interest Rates" table in this PDF' });
        consumedFiles.push(bySingle.pdf.full);
      } catch (e) {
        statusRows.push({ title: "Master Trust interest payments (PDF)", status: "err", detail: e.message + " (left in Inbox; P&I Paid will keep last month's values this run)" });
      }
    } else {
      statusRows.push({ title: "Master Trust interest payments (PDF)", status: "skip", detail: "No file provided -- P&I Paid will keep last month's values" });
    }

    statusRows.push({ title: "Recoveries", status: "skip", detail: "No file provided yet -- will be applied in a later run once it arrives" });

    const latestP = latest;
    const periodStartSerial = cellVal(ws, "B3");
    const periodStart = typeof periodStartSerial === "number" ? excelSerialToParts(periodStartSerial) : { y: latestP.y, m: latestP.m, d: 25 };

    const newWs = ClaimsEngine.buildNewMonthSheet(ws, latest.label, next.label, trustRows, { mt, cd, td, rk: null, pdfH }, periodStart, periodEnd);
    const mergedBuf = await XlsxStyleClone.insertSheetIntoWorkbook(bufToArrayBuffer(currentBuf), latest.label, next.label, newWs);
    currentBuf = Buffer.from(mergedBuf);
    didPhase1 = true;
    say('"' + next.label + '" built and merged into the master.');
  }

  // Re-resolve "latest" against whatever's now in currentBuf, for the recoveries pass.
  wb = XLSX.read(currentBuf, { type: "buffer", bookVBA: true, cellFormula: true, cellNF: true, cellStyles: true });
  latest = findLatestMonthSheet(wb);
  const targetLabel = latest.label;

  if (!doRecoveries) {
    if (bySingle.recoveries) say("Phase = build-only -- leaving the recoveries file in Inbox untouched for a later run.");
  } else if (bySingle.recoveries) {
    say('Applying recoveries to "' + targetLabel + '"...');
    const ws2 = wb.Sheets[targetLabel];
    const trustRows2 = readTrustRows(ws2);
    const tdFromSheet = ClaimsEngine.readTdFromSheet(ws2, trustRows2);
    const aqLookup = ClaimsEngine.buildAqLookup(trustRows2, tdFromSheet);

    let recoveries;
    if (/\.csv$/i.test(bySingle.recoveries.file)) {
      recoveries = ClaimsEngine.parseRecoveriesRows(null, fs.readFileSync(bySingle.recoveries.full, "utf8"));
    } else {
      recoveries = ClaimsEngine.parseRecoveriesRows(XLSX.read(fs.readFileSync(bySingle.recoveries.full), { type: "buffer" }));
    }
    const rk = ClaimsEngine.mapKeysAndValues(trustRows2, recoveries, aqLookup);
    const keyed = trustRows2.filter((t) => t.auKey).length;
    const matched = Object.keys(rk).length;
    statusRows.push({ title: "Recoveries", status: matched < keyed ? "warn" : "ok", detail: matched + "/" + keyed + " keyed trust rows matched" });

    const patchedWs = ClaimsEngine.applyRecoveriesToSheet(ws2, trustRows2, rk);
    const patchedBuf = await XlsxStyleClone.patchSheetInPlace(bufToArrayBuffer(currentBuf), targetLabel, patchedWs);
    currentBuf = Buffer.from(patchedBuf);
    didPhase2 = true;
    consumedFiles.push(bySingle.recoveries.full);

    const periodEndSerial = cellVal(ws2, "B3");
    negClaimRows = ClaimsEngine.fillNegativeClaimProcessing(trustRows2, tdFromSheet, periodEndSerial, ws2);
    negClaimSheetLabel = targetLabel;
    say("Recoveries applied.");
  } else if (didPhase1) {
    say("No recoveries file in Inbox yet -- run again once it arrives to apply it to \"" + targetLabel + "\".");
  }

  const ts = timestamp();
  let written = false, backupPath = null, archiveSubdir = null;
  if (didPhase1 || didPhase2) {
    backupPath = path.join(backupsDir, MASTER_NAME.replace(/\.xlsm$/, "") + "_" + ts + ".xlsm");
    fs.copyFileSync(masterPath, backupPath);
    fs.writeFileSync(masterPath, currentBuf);
    written = true;
    say("Backed up previous master to Backups/" + path.basename(backupPath) + " and wrote the updated master in place.");

    archiveSubdir = path.join(archiveDir, targetLabel);
    if (!fs.existsSync(archiveSubdir)) fs.mkdirSync(archiveSubdir, { recursive: true });
    consumedFiles.forEach((full) => {
      const dest = path.join(archiveSubdir, path.basename(full));
      fs.renameSync(full, dest);
    });
    say("Archived " + consumedFiles.length + " consumed file(s) into Archive/" + targetLabel + "/.");

    if (negClaimRows && negClaimRows.length) {
      const header = ["POLICY NUMBER", "POLICY NAME", "DISTRIBUTION DATE", "CLAIM AMOUNT", "PAYMENT COMMENT"];
      const lines = [header.map(csvEscape).join(",")];
      negClaimRows.forEach((r) => {
        lines.push([r.policy || "", "", fmtDateFromSerial(r.periodEnd), r.amount, r.name || ""].map(csvEscape).join(","));
      });
      const csvPath = path.join(archiveSubdir, "Negative_Claim_Processing_" + String(negClaimSheetLabel).replace(/\s+/g, "_") + ".csv");
      fs.writeFileSync(csvPath, lines.join("\r\n"));
      say("Wrote Negative Claim Processing CSV (" + negClaimRows.length + " rows) to Archive/" + targetLabel + "/.");
    }

    const logPath = path.join(archiveSubdir, "run_log_" + ts + ".txt");
    fs.writeFileSync(logPath, log.join("\n") + "\n\nStatus:\n" + statusRows.map((r) => "[" + r.status.toUpperCase() + "] " + r.title + " -- " + r.detail).join("\n") + "\n");
  } else {
    say("Nothing to do -- no new build inputs and no recoveries file, or the target month is already fully built.");
  }

  const result = {
    latestTabBefore: nextTabExists ? next.label : (didPhase1 ? latest.label : latest.label),
    targetLabel, didPhase1, didPhase2, written, backupPath, archiveSubdir,
    unclassified: unclassified.map((c) => c.file),
    statusRows,
  };
  console.log("RESULT_JSON:" + JSON.stringify(result));
  return result;
}

const folderArg = process.argv[2];
const phaseArg = (process.argv.find((a) => a.startsWith("--phase=")) || "").split("=")[1] || "both";
if (!folderArg) { console.error("Usage: node process_month.js <folder> [--phase=build|recoveries|both]"); process.exit(1); }
if (["build", "recoveries", "both"].indexOf(phaseArg) < 0) { console.error('--phase must be "build", "recoveries", or "both"'); process.exit(1); }
main(folderArg, phaseArg).catch((e) => { console.error("FATAL:", e.stack || e.message); process.exit(1); });
