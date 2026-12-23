"""Cross-check the RMBS-STL report's STL commutation % (analytics DB Commutation table) and Ambac holdings (Clearwater units) against the deal documents.
Inputs: commutation_nonzero.csv (SELECT of the Commutation table, active rows), RMBS-STL reference.json (held_units, total_bond_par), par figures typed from the legal documents (in $mm, original par)."""
import csv, json, sys
ENT = {1: "Fortress", 2: "Goldman", 3: "LibreMax", 4: "MS I", 5: "MS II", 6: "Perry", 7: "Goldman II", 8: "Goldman III", 9: "Angelo Gordon"}
ORIG = {"63543NAN1": 49.6, "63543NAP6": 49.6, "63543NAQ4": 49.5, "63543NAR2": 49.5, "63544BAB2": 550, "63544CAB0": 550, "63544DAG7": 67.5, "63544DAH5": 67.5, "63544DAJ1": 67.5, "63544DAK8": 67.5,
        "63544DAL6": 45, "63544EAG5": 67.5, "63544EAH3": 67.5, "63544EAJ9": 67.5, "63544EAK6": 67.5, "63544EAL4": 45, "63544EAD2": 31.4}
# commuted par per (cusip, entity) from the legal documents: AG / Libremax 2018 = Class O-1 only (O-RR is retained by Ambac)
DOC = {("63543NAN1", 1): 14.0, ("63543NAN1", 2): .5, ("63543NAN1", 3): 19.9, ("63543NAN1", 9): 3.15, ("63543NAP6", 1): 28.5, ("63543NAP6", 5): 13.2, ("63543NAP6", 9): 6.05,
       ("63543NAQ4", 1): 32.0, ("63543NAQ4", 3): 9.9, ("63543NAQ4", 9): 7.0, ("63543NAR2", 1): 30.5, ("63543NAR2", 3): 9.9, ("63543NAR2", 9): 6.55,
       ("63544BAB2", 2): 375, ("63544BAB2", 4): 45, ("63544BAB2", 8): 90, ("63544BAB2", 9): 38.0, ("63544CAB0", 2): 50, ("63544CAB0", 7): 256.456, ("63544CAB0", 8): 96.57, ("63544CAB0", 9): 67.716,
       ("63544DAG7", 1): 14.85, ("63544DAG7", 2): 26.0, ("63544DAG7", 3): .95 * 26.5, ("63544DAH5", 1): 33.575, ("63544DAH5", 2): 25.825, ("63544DAH5", 3): .95 * 7.675,
       ("63544DAJ1", 1): .325, ("63544DAJ1", 5): 60.95, ("63544DAK8", 5): 61.425, ("63544DAL6", 1): 6.3, ("63544DAL6", 3): .95 * 35.7, ("63544DAL6", 9): 1.8,
       ("63544EAG5", 1): 12.95, ("63544EAG5", 2): 20.725, ("63544EAG5", 3): .95 * 32.4, ("63544EAH3", 1): 47.35, ("63544EAH3", 2): 1.075, ("63544EAH3", 3): .95 * 16.85,
       ("63544EAJ9", 5): 61.425, ("63544EAK6", 1): 3.75, ("63544EAK6", 5): 57.325, ("63544EAL4", 1): 8.7, ("63544EAL4", 3): .95 * 31.5, ("63544EAL4", 9): 3.4,
       ("63544EAD2", 1): 12.9, ("63544EAD2", 2): 9.9}
# pieces Ambac owns through the commutations (original par, $mm): O-RR 5%, MS II Class 2, standing sell order bonds
OWN = {"63543NAN1": .25 + .05, "63543NAP6": 1.3 + .4 + .05, "63543NAQ4": .45 + .05, "63543NAR2": .4 + .05, "63544BAB2": 2.0, "63544CAB0": 3.565,
       "63544DAG7": 1.325 + .025, "63544DAH5": .38375 + .025, "63544DAJ1": 6.025, "63544DAK8": 6.075, "63544DAL6": 1.785 + .175 + .05, "63544EAG5": 1.62 + .025, "63544EAH3": .8425 + .025,
       "63544EAJ9": 6.075, "63544EAK6": 5.675, "63544EAL4": 1.575 + .275 + .05}
db = [r for r in csv.reader(open(sys.argv[1])) if r[4] == "Y"]
ref = json.load(open(sys.argv[2]))
out1, out2 = [], []
for c, e, _d, pct, _a in db:
    e = int(e); pct = float(pct)
    if c not in ORIG or (c, e) not in DOC:
        continue
    exp = DOC[(c, e)] / ORIG[c] * 100
    out1.append([c, ref["held_desc"].get(c, ""), ENT[e], round(pct, 4), round(exp, 4), round(pct - exp, 4), "OK" if abs(pct - exp) < 0.02 else "DIFF"])
for c in OWN:
    held = ref["held_units"].get(c) / 1e6
    cur = ref["app"][c]["total_bond_par"] / 1e6
    f = cur / ORIG[c]
    commuted = sum(v for (k, e), v in DOC.items() if k == c)
    rest_orig = ORIG[c] - commuted
    out2.append([c, ref["held_desc"][c], ORIG[c], round(cur, 3), round(f, 4), round(commuted, 3), round(rest_orig, 3), round(OWN[c], 3), round(OWN[c] * f, 3), round(held, 3), round(held - OWN[c] * f, 3), round(rest_orig * f, 3)])
w = csv.writer(open("reference/rmbs_stl_commutation_pct_vs_docs_2026-12-23.csv", "w", newline=""))
w.writerow(["cusip", "bond", "entity", "report_pct", "docs_pct", "diff_pp", "status"]); w.writerows(out1)
w = csv.writer(open("reference/rmbs_stl_ambac_holdings_vs_docs_2026-12-23.csv", "w", newline=""))
w.writerow(["cusip", "bond", "orig_par_mm", "current_par_mm", "factor", "commuted_par_docs_mm", "uncommuted_orig_mm", "via_commutation_orig_mm", "via_commutation_current_mm", "held_units_mm", "held_minus_via_commutation_mm", "uncommuted_current_mm"]); w.writerows(out2)
for r in out1:
    if r[-1] != "OK": print("PCT", r)
for r in out2: print("HOLD", r[1], "held", r[9], "via-comm", r[8], "diff", r[10], "uncommuted(cur)", r[11])
