---
name: "claims-commutation-new-month-build"
description: "Build the next month's tab in Hartmut's \"Claims Commutation Check - Master.xlsm\" (Ambac Student Loan trusts: Master Trust, NCSLT 2007-3, NCSLT 2007-4) directly from the raw input files sitting in the OneDrive Inbox folder, write the merged result back into the live master workbook, and refresh the read-only history viewer page to match. Use this whenever the user asks to run/build the new month, process this month's claims files, or refresh the master workbook -- and does NOT mention recoveries/treasury data (that is the separate \"claims-commutation-apply-recoveries\" skill)."
---

# Claims Commutation Check -- New Month Build

This skill builds the *next* month's tab in the master workbook (e.g. "Sep 2026" from
"Aug 2026") from that month's raw input files, and writes the result directly into the
real `Claims Commutation Check - Master.xlsm` -- no manual Excel "Move or Copy" step.
It then immediately refreshes the companion read-only "Claims Commutation History" page
so the two never drift out of sync (see step 10 below) -- this is a required, automatic
part of the run, not a separate ask.

It does **not** touch recoveries/treasury data. That is always a separate, later step --
use the `claims-commutation-apply-recoveries` skill for it once the treasury/recoveries
file arrives.

## The folder

Everything lives in one OneDrive-synced folder (connect it via the desktop app's folder
picker if it isn't already connected to the session):

```
Claims and Commutations Check/
  Claims Commutation Check - Master.xlsm   <- fixed name, canonical, always in place
  Inbox/                                    <- this month's raw input files land here
  Archive/<Month YYYY>/                     <- consumed input files + a run log, after a successful run
  Backups/                                  <- a timestamped pre-run copy of the master, before every write
  Claims_Commutation_History.html           <- the read-only history viewer, refreshed by step 10
```

Confirm the exact OneDrive path with the user if you don't already know it (it's under
their OneDrive, something like `...\AAC Risk Department - Documents\Structured Portfolio
Mgmt\Student Loans\Claims and Commutations Check`). On SharePoint it is
`Shared Documents/Structured Portfolio Mgmt/Student Loans/Claims and Commutations Check`
(site AACRiskDepartment).

The Inbox for a given month normally contains: the trustee reports zip, the 2007-3 and
2007-4 claim schedule .xlsx files, the two Master Trust claim schedule .xlsx files (policy
numbers AB0676BE and AB0900BE -- these are sometimes password-protected exports; if so,
ask the user for an "unprotected" re-save rather than attempting to bypass the
protection), and the `ncm1 <Month Year>.pdf`. The recoveries/treasury file is deliberately
NOT expected here -- leave it alone if present. Master Trust schedules have arrived named
`..._unprotected.xlsx` and, in Nov 2026, `..._copy.xlsx`; the name does not matter, the
classifier keys on `0676`/`0900` in the filename.

## Two ways to get the files into the session

**A. Device bridge (preferred, when it works).** `mcp__remote-devices__*` tools reach the
user's OneDrive-synced folder. Many sessions have them disabled by org policy ("Computer
access is disabled by your organization's policy"). Call `get_device_info` once; if it
fails, do not retry or work around it -- use B.

**B. Files attached in chat (current reality since Oct 2026).** The Microsoft 365 connector
(`sharepoint_folder_search`, `read_resource` on the folder path) CAN list the Inbox and the
master's size, which is useful to confirm what is there, but it returns text only and cannot
download binaries (.xlsm/.xlsx/.zip/.pdf). So ask the user to attach: the current
`Claims Commutation Check - Master.xlsm` (the post-recoveries version of the previous
month, saved from OneDrive), `ncm1 <Month Year>.pdf`, the trustee zip, the 2007-3 and 2007-4
schedules, and both Master Trust schedules. Attached files land in
`/root/.claude/uploads/<session>/` with an 8-character id prefix
(`02e16028-Claims_Commutation_Check_-_Master.xlsm`); copy them into the scratch Inbox under
clean names (strip the prefix; the `ncm1 <Month Year>.pdf` name should keep "ncm1" and the
month; the zip keeps `.zip`; schedules keep `2007-3`/`2007-4`/`0676`/`0900` in the name).
A password-protected .xlsx is an OLE file (starts with bytes D0 CF 11 E0), an unprotected one
is a zip (starts with `PK`) -- check this before running. The cloud session can never write
to OneDrive in mode B: deliver every output with SendUserFile (see step 8) and tell Hartmut
to save them himself.

## How to run it

1. **List the Inbox** (mode A: `device_list_dir`; mode B: the folder listing through the
   Microsoft 365 connector, or just the attachments) to see what's actually there.
2. **Stage** the master workbook and every file in Inbox up into the cloud sandbox
   (mode A: `device_stage_files`; mode B: they are already under the uploads folder).
3. **Copy into a fresh local scratch folder** (never operate on the staged/uploads folder
   directly -- old stale files can linger there from earlier stages, and the scratchpad can
   be wiped between sessions, so always build a NEW scratch dir), matching this layout:
   ```
   <scratch>/Claims Commutation Check - Master.xlsm
   <scratch>/Inbox/<all the staged Inbox files>
   <scratch>/Archive/
   <scratch>/Backups/
   <scratch>/scripts/        <- copy of this skill's scripts/ folder
   ```
   Keep a pristine copy of the pre-run master outside `<scratch>` for the zip-entry diff.
4. **Install dependencies once per session** for `scripts/`: `npm install --prefix
   scripts` (needs `jszip`, `xlsx`, `pdfjs-dist`; pin the same versions as
   `scripts/package.json`: jszip 3.10.1, xlsx 0.18.5, pdfjs-dist 3.11.174).

   **4a. If npm fails (ENOTFOUND or 403 for registry.npmjs.org), do NOT retry or try to
   bypass it.** The registry is in `no_proxy`, so npm goes direct and gets ENOTFOUND; to see
   the real answer test once with `curl --noproxy '' -x "$HTTPS_PROXY" -o /dev/null -w
   '%{http_code}' https://registry.npmjs.org/xlsx` (the proxy port changes between sessions,
   so use `$HTTPS_PROXY`, never a hard-coded port). A 403 is an org network-policy denial
   (Oct-Dec 2026 it was denied). Tell Hartmut that IT must add `registry.npmjs.org` to the
   allowed domains in the organization's Claude network access settings (admin settings,
   Capabilities), or he can attach the two package tarballs, which he can download in his own
   browser:
   - `https://registry.npmjs.org/xlsx/-/xlsx-0.18.5.tgz`
   - `https://registry.npmjs.org/pdfjs-dist/-/pdfjs-dist-3.11.174.tgz`

   With both tarballs attached (worked Dec 2026): unpack each with `tar -xzf` into its own
   empty temp dir, copy the resulting `package/` contents into
   `<scratch>/scripts/node_modules/xlsx` and `<scratch>/scripts/node_modules/pdfjs-dist`, and
   copy jszip 3.10.1 plus its dependencies from the image's preinstalled
   `/opt/npm-tools/node_modules` (`jszip core-util-is immediate inherits isarray lie pako
   process-nextick-args readable-stream safe-buffer setimmediate string_decoder util-deprecate`)
   into the same `node_modules`. Confirm with `cd scripts && node -e 'require("jszip");
   require("xlsx"); require("pdfjs-dist/legacy/build/pdf.js"); console.log("ok")'` (the pdfjs
   "Cannot polyfill DOMMatrix/Path2D" warnings are harmless). Do not substitute a different
   pdfjs-dist version (the image's copy is 6.x with a different API) and do not rewrite the
   engine to avoid SheetJS.

4b. **Apply the multi-period interest patch to the scratch engine.** The Master Trust
   "P&I Paid" anchors (H8 AR-13, H14 AR-14, H19 AR-15, H24 AR-16) come from the trustee
   PDF's "11. Note Interest Rates" table, which lists EVERY accrual period on file per
   CUSIP. Periods are 28 days, so a monthly window can contain TWO period end dates for a
   CUSIP (Sep 2026: AR-15 ended 8/25 and 9/22 and AR-16 ended 8/27 and 9/24 -- both periods
   were paid in the 9/25 distribution). The stock `extractNoteInterestRates` keeps only the
   single latest closed period, which understates H and makes check columns U/V fail. The
   patch makes it SUM every period whose end date is in [prior month's cutoff day, this
   month's cutoff day) (the 25th; a period ending exactly on the prior 25th belongs to this
   month, one ending on this 25th belongs to next month), falling back to the old
   latest-closed-period behaviour if no row is in the window. Synced skill files on disk
   reset every session, so re-apply it every run: create
   `<scratch>/scripts/patch_engine_noteinterest.js` with EXACTLY this content and run
   `node scripts/patch_engine_noteinterest.js scripts/engine.js` (idempotent: a second run
   prints "already patched"; "anchor not found" means the engine changed -- stop and tell
   the user rather than improvising):

```javascript
// Idempotent patch for the new-month-build copy of scripts/engine.js (extractNoteInterestRates).
// WHY: the Master Trust "P&I Paid" anchors (H8 AR-13, H14 AR-14, H19 AR-15, H24 AR-16) come from the trustee PDF's
// "11. Note Interest Rates" table, which lists EVERY accrual period on file per CUSIP. Periods are 28 days, so a
// monthly window can contain TWO period end dates for a CUSIP (Sep 2026: AR-15 ended 8/25 and 9/22, AR-16 ended
// 8/27 and 9/24 -- both were paid in the 9/25 distribution). The old logic kept only the single latest closed
// period, understating H and breaking the Calculated-vs-Actual check columns U/V.
// WHAT: for each CUSIP, SUM every row whose period END date falls in [prev month's cutoff day, this month's cutoff day)
// where the cutoff is periodEndDate (the 25th). If no row falls in the window, fall back to the old behaviour
// (latest closed period). Keeps the existing "end date strictly before the cutoff" rule at the top of the window.
const fs = require("fs");
const file = process.argv[2];
if (!file) { console.error("usage: node patch_engine_noteinterest.js <path/to/engine.js>"); process.exit(1); }
let src = fs.readFileSync(file, "utf8");
if (src.includes("MULTI_PERIOD_INTEREST")) { console.log("engine.js already patched"); process.exit(0); }
function replaceOnce(from, to, label) {
  if (src.split(from).length !== 2) { console.error("anchor not found exactly once (" + label + ") - engine.js changed; patch by hand"); process.exit(2); }
  src = src.replace(from, () => to);
}
replaceOnce(
  "  const latest = {}; // cusip -> {endDate: Date, amount}\n",
  "  const latest = {}; // cusip -> {endDate: Date, amount}\n  const allRows = {}; // cusip -> [{endDate, amount}] (MULTI_PERIOD_INTEREST)\n",
  "latest decl");
replaceOnce(
  "    if (!prev || endDate > prev.endDate) latest[cusip] = { endDate, amount };\n  }\n  const result = {};\n  for (const cusip in latest) result[cusip] = latest[cusip].amount;\n  return result;\n}",
  `    if (!prev || endDate > prev.endDate) latest[cusip] = { endDate, amount };
    (allRows[cusip] = allRows[cusip] || []).push({ endDate, amount });
  }
  // MULTI_PERIOD_INTEREST: sum every period whose end date is in [prev month's cutoff day, this cutoff) per CUSIP.
  const lower = periodEndDate
    ? new Date(Date.UTC(periodEndDate.getUTCFullYear(), periodEndDate.getUTCMonth() - 1, periodEndDate.getUTCDate()))
    : null;
  const result = {};
  for (const cusip in latest) {
    let sum = null;
    if (lower) {
      const inWindow = allRows[cusip].filter((x) => x.endDate >= lower);
      if (inWindow.length) sum = inWindow.reduce((s, x) => s + x.amount, 0);
    }
    result[cusip] = sum !== null ? Math.round(sum * 100) / 100 : latest[cusip].amount;
  }
  return result;
}`,
  "result block");
fs.writeFileSync(file, src);
console.log("patched", file);
```

5. **Run the build phase only**:
   ```
   node scripts/process_month.js <scratch> --phase=build
   ```
   Read the `RESULT_JSON:` line it prints. If `didPhase1` is `false` and there were no
   new build inputs, or the next month's tab already existed, there is nothing to write
   -- stop here and tell the user (and skip step 10, since nothing changed). Note that
   `latestTabBefore` in the JSON prints the NEW tab's name; the log line `Master workbook
   latest tab: "<prev>"` shows the previous month.
6. **Validate the output** before writing anything back to the real OneDrive file:
   re-open the new `<scratch>/Claims Commutation Check - Master.xlsm` (Python
   `openpyxl(keep_vba=True)` or SheetJS) and confirm: the sheet count grew by exactly
   one, the VBA archive is still present, the new month tab has real (non-blank) values
   in the trust rows, and a zip-entry diff against the original master shows changes
   only to the new worksheet part, `[Content_Types].xml`, `xl/_rels/workbook.xml.rels`,
   `xl/workbook.xml`, and the removed `xl/calcChain.xml` (when the original had one) --
   nothing else.
6b. **Prove the check columns are all TRUE.** Cached values on the new tab are stripped, so
   recalculate a scratch COPY first (`soffice --headless --convert-to xlsx` on a copy of
   the new master, see the recalculation caveat under step 10), read the recalculated
   `.xlsx`, and confirm that on the new tab rows 8-75 have NO `FALSE` in columns U
   (`=ABS(S-Q)<1`), V (`=ABS(T-R)<1`), AE and AL (LibreOffice may store TRUE as `1`; Oct
   2026 showed 155 TRUE + 18 as 1, Nov 2026 all 173 TRUE), and that H8/H14/H19/H24 look right
   (Sep 2026: 230,484.90 / 276,014.08 / 556,944.30 / 555,201.90; Oct 2026: 233,429.02 /
   281,827.20 / 285,288.30 / 285,367.50; Nov 2026: 238,763.17 / 286,816.96 / 286,614.90 /
   286,803.00). If U fails on the Master Trust AR rows, check the PDF's Note Interest Rates
   table against step 4b. If V fails, the trustee's own investor report may be wrong:
   compare the same CUSIP's Owned Bond Claim Payment across the other trusts (it should be
   the same per-CUSIP rate), and if the trustee erred, tell the user with the trust names
   and dollar differences so they can get corrected reports -- do not hand-edit the trustee
   figures. Also confirm 48 unique trust names and report the new tab's "Total All Deals for
   month:" claims (I), negative claim entries (AN) and the Comm % cell for the summary.
7. **Never write to the real OneDrive master without that validation passing.** If any
   input source came back `"err"` in `statusRows` (e.g. a still-password-protected
   file), that source's rows keep last month's values for this run and its file is left
   in Inbox untouched -- tell the user plainly which source failed and why, and that
   they can re-run once it's fixed.
8. **Commit the results.**
   - Mode A (device bridge): `SendUserFile` (to get file_uuids) then `device_commit_files`,
     writing the new master back to its original path (pass the `expectedMtimeMs` you
     recorded when staging it, so a newer edit by the user is never silently overwritten),
     the local backup file `process_month.js` wrote into `<scratch>/Backups/` to the real
     `Backups/` folder, and every file `process_month.js` moved into
     `<scratch>/Archive/<Month>/` (the consumed inputs plus its `run_log_*.txt`) to the real
     `Archive/<Month>/` folder.
   - Mode B (attachments only): `SendUserFile` the new master (suggest keeping the filename
     `Claims Commutation Check - Master.xlsm`), the pre-run backup (name it `Backup - Claims
     Commutation Check - Master (pre-<Mon YYYY>).xlsm`), the run log, and the refreshed
     history viewer, and tell Hartmut exactly where each belongs (master over the old one,
     backup into `Backups/`, run log into a new `Archive/<Mon YYYY>/`, history html over
     `Claims_Commutation_History.html`). Do not attempt to write to SharePoint through the
     Microsoft 365 connector unless he asks.
9. **This session cannot delete files on the user's OneDrive.** The consumed input
   files are now archived (copied) into `Archive/<Month>/`, but they are still sitting
   in the real `Inbox/` too. Tell the user plainly which files they should delete or
   move out of `Inbox/` before the next run, so next month's classification doesn't pick
   up stale files by mistake.
10. **Immediately refresh and republish the history viewer -- do not wait to be asked,
    and do not defer this to a later turn.** Run the `claims-commutation-history-viewer`
    skill's own steps 2 through 6 (regenerate the dataset, rebuild the page from its
    template, validate headlessly, publish to its existing Artifact URL, `SendUserFile`,
    and (mode A only) `device_commit_files` to `Claims_Commutation_History.html`) against
    the master you just built. Read that skill's SKILL.md for the exact template and
    known locations (persisted Artifact URL, delivery filename) rather than improvising.
    The extractor is the first fenced ```javascript block (sed the line range between the
    fences into `extract_history.js`) and the template is the fenced ```html block (into
    `history_viewer.html`); use `grep -n '^```'` to find the fences. Set up a `node_modules`
    symlink to the scratch build's `scripts/node_modules` so `require("xlsx")` resolves.

    **Artifact publish refused ("a newer version ... is live").** The apply-recoveries step
    publishes the same page, so after a Step 2 in another session the live version is newer
    than what you have read. The tool saves that live source under
    `/root/.claude/projects/.../tool-results/artifact-<id>-<version>.html`. Do not resend
    blindly: (a) compare the live file to yours with everything inside
    `<script id="history-data" ...>` masked -- they should differ only by the doctype/head/
    body wrapper the Artifact tool adds -- and confirm every month the two data sets share is
    identical and yours has one more month; (b) `Read` a few lines of the saved file (the tool
    requires you to have viewed it); (c) publish your file again unchanged. If the template
    or older months differ, stop and tell Hartmut instead of overwriting.

    **Recalculation caveat -- read this before extracting data for the just-built
    month.** The build in steps 5-8 clones the previous month's tab forward and then
    strips the *cached value* from every formula cell sheet-wide (not just subtotals --
    this includes per-row formulas like `Negative Claims = -AN{row}`), because those
    cached values reflect last month's inputs and would be wrong if left in place. This
    is correct behavior for Excel (which recalculates automatically on open), but it
    means the freshly-built `.xlsm`, read directly by a script with no formula
    engine (e.g. the history-viewer's `extract_history.js`, which reads raw SheetJS
    values), will show the new month's claim/recovery figures as zero or blank until
    something forces a recalculation. Before running the history-viewer's extraction
    step against a newly-built month, make a throwaway scratch copy of the
    just-built master and force a full recalculation with LibreOffice (already
    available in this environment):
    ```
    cp "<scratch>/Claims Commutation Check - Master.xlsm" master_for_recalc.xlsm
    soffice --headless --convert-to xlsx master_for_recalc.xlsm
    ```
    Then run the extraction against the resulting `master_for_recalc.xlsx`, never
    against the raw just-built `.xlsm`. Sanity-check the output afterward: the new
    month's `claim` and `recoveries` figures should be real, non-zero dollar amounts,
    not 0/NaN -- if they're still zero, the recalculation step was skipped or failed,
    not that the data is genuinely empty. This recalculated copy is scratch-only and is
    never written back to OneDrive; the real master on OneDrive stays exactly as
    `process_month.js` produced it in step 8.

## Safety rules (do not skip these)

- Never write to the real master workbook without first validating a locally-built copy.
- Always back up the pre-run master before overwriting it (the script does this
  automatically -- just make sure the backup actually gets committed to the real
  `Backups/` folder too, or handed to the user in mode B).
- Never attempt to crack, bypass, or remove password protection on an input file. If a
  Master Trust claim schedule is still protected, ask the user for an unprotected
  re-save.
- Never work around a network-policy denial (403) or a disabled device bridge; report it
  and use the supported fallbacks above.
- If anything about the folder layout, file naming, or classification looks different
  from what's described here, stop and ask rather than guessing.
- Never skip step 10. The history viewer is a standing companion to this workbook --
  every time the master changes, the page must change with it in the same run, without
  Hartmut having to ask separately.