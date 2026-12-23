# AAC-STL-Commutations

Analysis, tie-out and monthly verification of the Ambac Student Loan (NCSLT / NCMT) **commutation trusts** (about 48 trusts, Class I / O-1 / O-RR), by commutation party (Fortress, Goldman Sachs, Morgan Stanley, Libremax, Angelo Gordon).

## Sources (READ-ONLY - never modify, work on copies)
- Legal documents: `P:\Loss Reserving Group\Student Loans\Commutations\Trust Legal Documentation\` (per counterparty). Text extracted to `reference/legal_text/` (index `_index.tsv`; about 88 PDFs are scanned, need OCR).
- Commutation data: `P:\Loss Reserving Group\Student Loans\Commutations\` (Intex trust/CUSIP list, `Reporting\Commutation Data.xlsx`, `Commutation Loss Summaries\Legal Names of Commutation Trusts.xlsx`).
- Monthly check folder (OneDrive): `...\Structured Portfolio Mgmt\Student Loans\Claims and Commutations Check\` - `Claims Commutation Check - Master.xlsm`, `Claims_Commutation_History.html`, `Inbox\`, `Archive\`, `Backups\`. The pack in `.claude/skills` is the monthly process; see `docs/onedrive_folder_CLAUDE_notes.md` for its local-mode rules (run builds on a scratch copy outside OneDrive, validate, only then copy results back).

## Sibling projects (reference / share data)
- `P:\ABKMBS\Projects\AAC-Liability-Management` (RMBS-STL Model.html, Intex runs). The shared cross-model history DB is `P:\ABKMBS\Projects\AAC-Console\shared-data\db\aac_history.db`.

## Rules
- Excel master is the book of record; code writes only to NEW copies; originals and OneDrive stay as they are.
- Commit and push only when the user says so. Never handle passwords or tokens. No references to Claude in output file names.
- Outputs go to `outputs/` (not committed).
- Not a licensed advisor.

## Status
- First-pass par tie-out: `reference/par_tieout_2026-12-23.csv` (legal par vs Intex list). Open: Fortress 2007-3 A-3-AR-3/-4 3.0mm swap, 2007-4 A-2-AR-4 (12.9 vs 11.0), trusts missing from the Intex list (GS 2011, 3 Morgan Stanley, Angelo Gordon 2024), GS II/III 2016, MS II 2015, Libremax 2018 other trusts, scanned PDFs.

## Reference files (user decision 2026-12-23)
- `Claims Commutation Check - Master.xlsm` (OneDrive check folder) is the reference point and must stay as is - never change it in place; the monthly process writes new versions only after validation (see skills).
- `Claims_Commutation_History.html` is the monthly output, produced every time the monthly process runs (not a deck).
