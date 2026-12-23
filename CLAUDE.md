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
- Par tie-out (legal documents vs Intex list): `reference/par_tieout_2026-12-23.csv`; cash tie-out (Gordian claims vs Class I consideration): `reference/claims_vs_class_I_consideration_2026-12-23.csv`. Open items: Fortress 2007-3 A-3-AR-3/-4 3.0mm swap, 2007-4 A-2-AR-4 (12.9 vs 11.0), trusts missing from the Intex list (GS 2011, 3 Morgan Stanley I, Angelo Gordon 2024), Libremax 2018 Class I consideration, AG 2024 not in Commutation Data. OCR of scanned PDFs via `tools/ocr_pdfs.py` (needs pymupdf, rapidocr-onnxruntime).
- RMBS-STL cross-check (2026-12-23): `tools/crosscheck_rmbs_stl.py`; results `reference/rmbs_stl_commutation_pct_vs_docs_2026-12-23.csv` and `reference/rmbs_stl_ambac_holdings_vs_docs_2026-12-23.csv`. Report commutation % = analytics DB Commutation table (Active=Y); Libremax 2018 and Angelo Gordon % are Class O-1 only (Class O-RR, the 5% Ambac retains, is not commuted and equals most of the Clearwater holding).
