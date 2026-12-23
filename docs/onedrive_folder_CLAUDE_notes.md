# Claims Commutation Check (Ambac Student Loan trusts) - local Claude Code notes

Put this file in the OneDrive folder `Claims and Commutations Check` (or its parent) and start Claude Code there.

## What this folder is
- `Claims Commutation Check - Master.xlsm` is the canonical workbook (one tab per month; Master Trust, NCSLT 2007-3, NCSLT 2007-4).
- `Inbox/` holds the month's raw files; `Archive/<Mon YYYY>/` the consumed files + run log; `Backups/` timestamped pre-run masters; `Claims_Commutation_History.html` is the history viewer.
- Monthly cycle: Step 1 = new month build (no treasury yet) -> Step 2 = apply the treasury/recoveries file -> refresh history viewer -> draft the "NCSLT Commutation Payments" email (draft only, never send).

## Skills
Four project/personal skills: claims-commutation-new-month-build, -apply-recoveries, -history-viewer, -notification-email. Follow them, with the local-mode differences below.

## Local-mode differences (the skills were written for a cloud session)
- You work on the real files directly. Ignore all staging/attachment steps (device_stage_files, device_commit_files, SendUserFile, uploads folder).
- Never run the build on the live folder first. Copy the master + Inbox files to a scratch folder OUTSIDE OneDrive, run `node scripts/process_month.js <scratch> --phase=build` (or `--phase=recoveries`) there, validate, and only then copy the new master, the backup, and the Archive/<Month> files into the real folder. Keep a pristine copy of the pre-run master for the zip diff.
- Copy the skill's `scripts/` folder into the scratch folder and run `npm install --prefix scripts` (jszip 3.10.1, xlsx 0.18.5, pdfjs-dist 3.11.174). Re-apply the engine patches embedded in the SKILL.md files every run (patch_engine_noteinterest.js for Step 1, patch_engine_multicredit.js for Step 2) - they are not in the scripts folder.
- Validation needs a recalculation of a scratch COPY (cached values are stripped): LibreOffice `soffice --headless --convert-to xlsx` if installed; otherwise open the new master in Excel, let it recalculate, and save a scratch copy as .xlsx for the check scripts. Check columns U/V/AE/AL must be TRUE; Step 2: rows not tied 0 and sum AQ = sum AR.
- The history viewer cannot be published to the claude.ai artifact page from Claude Code. Build the html as the skill describes and save it as `Claims_Commutation_History.html` in this folder (the old published page will not update).
- Never remove password protection from an input file; ask for an unprotected re-save.
- Do not delete Inbox files; tell the user which to remove.
- Treasury file layouts seen: bank CSV/xlsx with AS OF DATE, ACCOUNT NUMBER, TRAN TYPE, AMOUNT, DESCRIPTION (works as is); a 136-column "Settled Cash Statement" (needs conversion: ACCOUNT NUMBER = Cash Account Number, TRAN TYPE = CR if Main Transaction Code is C/RC else DB, AMOUNT = Transaction Amount Local, DESCRIPTION = Transaction Description 1-6 joined). Prefer asking for the bank layout.
