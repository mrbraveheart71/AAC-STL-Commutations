# RMBS-STL report vs commutation trust documents (2026-12-23)

## Par ex commuted: report (analytics DB Commutation %) vs exposure system (Account Type Report R0791, 12/6/2026), to the cent
| Deal | Report: sum(bond par x (1-comm %)) | ATR gross par | Diff |
|---|---|---|---|
| NCM1 (AB0676BE 11,376,774.19 + AB0900BE 3,150,000.00) | 14,526,774.19 | 14,526,774.19 | 0.00 |
| NCT0703 (AB1114BE) | 18,526,345.24 | 18,526,345.24 | 0.00 |
| NCT0704 (AB1115BE) | 73,169,983.22 | 73,169,983.22 | 0.00 |

## Angelo Gordon 2003-AR-13 (63543NAN1)
- DB / ATR: AG commuted 7.617896% = 3,150,000 (Class O-1: 63 units x 50,000) / 41,350,000 (balance on 3/6/2024). Par ex commuted 9,521,774.19.
- Doc reading as ORIGINAL face (3.15mm / 49.6mm = 6.3508%) would give par ex commuted 10,046,... : 0.52mm higher than the exposure system.
- Evidence the 3.15mm is current face (so DB/ATR are right): (1) Clearwater holding 400,000 = 250,000 O-RR + 50,000 standing sell order + 100,000 bought Feb-2026 (two 50,000 buys at 96.0) with NO scaling by the 0.8337 bond factor; (2) O-1 purchase price 250,138 = 7.94% of 3.15mm, in line with 2003-AR-14/2005-AR-15/AR-16 (7.97%, 8.00%, 8.00%).
- Doc wording ("$3,400,000 original principal balance") is boilerplate; the A-3-L trusts say "principal balance".

## Clearwater trading history (2008-11-06 .. 2026-12-21, 2,362 rows) for the 16 bonds
- Buys: 63543NAN1 50,000 (trade 2/6/26, settle 2/9) + 50,000 (trade 2/9/26, settle 2/10) at 96.0 = 100,000; 63543NAP6 100,000 (2/6/26, settle 2/9) at 96.0.
- No purchase for 63544EAK6 (extra 750,000) or 63544DAJ1 (extra ~175,000-188,000); the only other rows are paydown / capitalization of interest on the two A-3-L bonds.
