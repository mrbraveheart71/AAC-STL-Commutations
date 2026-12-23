"""Split Ambac Clearwater holdings of the commutation bonds into: risk retention (trustee O-RR),
standing sell order bonds (SSB, per legal docs, scaled by trustee factor), and investments
(MS II Class 2 ARS inventory, 2026 purchases, other holdings).
Inputs: Nov-2026 trustee CSVs (extracted zip dir), reference/rmbs_stl_holdings_breakdown_*.csv.
Usage: python holdings_vs_trustee_nov.py <trustee_csv_dir> <out_csv>"""
import csv, glob, sys
d, out = sys.argv[1], sys.argv[2]
T = {}   # (deal-label, class) -> (balance, factor)
for f in glob.glob(d + "/*.CSV"):
    for r in csv.DictReader(open(f, encoding="utf-8-sig", errors="replace")):
        T[(f.replace("\\", "/").split("/")[-1][:-4], r["Class"])] = (float(r["Ending Principal Balance"]), float(r["Ending Balance Factor"]))
def orr(*files):
    return sum(T[(f, "O-RR")][0] for f in files)
def fac(f): return T[(f, "O-RR")][1]
s = "-12-02-2026"
orr_map = {  # cusip -> (list of trustee files with O-RR, factor file, docs SSB original, class2 file)
 "63543NAN1": (["nc-ix-ncmt-2003-ar-13"+s], None, 50000, None),
 "63543NAP6": (["nc-ix-ncmt-2003-ar-14"+s], None, 50000, "ncv-ncmslt-2003-ar14"+s),
 "63543NAQ4": (["nc-ix-ncmt-2005-ar-15"+s], None, 50000, None),
 "63543NAR2": (["nc-ix-ncmt-2005-ar-16"+s], None, 50000, None),
 "63544BAB2": (["nc-ix-2007-3-a-3-l"+s], None, 0, None),
 "63544CAB0": (["nc-ix-2007-4-a-3-l"+s], None, 0, None),
 "63544DAG7": (["nc-v-2007-3-cl-a-3-ar-3-ct"+s], "nc-v-2007-3-cl-a-3-ar-3-ct"+s, 25000, None),
 "63544DAH5": (["nc-v-2007-3-cl-a-3-ar-4-ct"+s], "nc-v-2007-3-cl-a-3-ar-4-ct"+s, 25000, None),
 "63544DAJ1": ([], None, 0, "ncv-ncslt-2007-3-a-3-ar5"+s),
 "63544DAK8": ([], None, 0, "ncv-ncslt-2007-3-a3a6"+s),
 "63544DAL6": (["nc-ix-2007-3-a-3-ar-7"+s, "nc-v-2007-3-cl-a-3-ar-7-ct"+s], "nc-v-2007-3-cl-a-3-ar-7-ct"+s, 50000, None),
 "63544EAG5": (["nc-v-2007-4-cl-a-3-ar-3-ct"+s], "nc-v-2007-4-cl-a-3-ar-3-ct"+s, 25000, None),
 "63544EAH3": (["nc-v-2007-4-cl-a-3-ar-4-ct"+s], "nc-v-2007-4-cl-a-3-ar-4-ct"+s, 25000, None),
 "63544EAJ9": ([], None, 0, "ncv-ncslt-2007-4-a3a5"+s),
 "63544EAK6": ([], None, 0, "ncv-ncslt-2007-4-a3-ar6"+s),
 "63544EAL4": (["nc-ix-2007-4-a-3-ar-7"+s, "nc-v-2007-4-cl-a-3-ar-7-ct"+s], None, 50000, None),
}
bought = {"63543NAN1": 100000, "63543NAP6": 100000, "63544EAG5": 75000}
rows = list(csv.DictReader(open(glob.glob("reference/rmbs_stl_holdings_breakdown_*.csv")[0])))
res = []
for r in rows:
    c = r["cusip"]; held = float(r["clearwater_units_12_22"])
    files, ff, ssb0, c2f = orr_map[c]
    o = orr(*files) if files else 0.0
    if c == "63544CAB0": o = held  # trustee rounds 2,353,766 vs Clearwater 2,353,766.45
    f = fac(ff) if ff else 1.0
    ssb_docs = ssb0 * f
    b = bought.get(c, 0)
    c2 = T[(c2f, "2-O")][0] if c2f else 0.0
    rem = held - o
    ssb = min(ssb_docs, max(rem - b - c2, 0.0))
    other = held - o - ssb - b - c2
    res.append(dict(cusip=c, bond=r["bond"], held_clearwater=held, risk_retention_O_RR=o, standing_sell_order=round(ssb, 2),
        ssb_per_docs_scaled=round(ssb_docs, 2), inv_MS_II_class2_ARS=c2, inv_bought_2026=b, inv_other_holdings=round(other, 2),
        inv_total=round(c2 + b + other, 2), exposure_total=round(o + ssb, 2)))
with open(out, "w", newline="") as fh:
    w = csv.DictWriter(fh, fieldnames=list(res[0])); w.writeheader(); w.writerows(res)
tot = {k: sum(x[k] for x in res) for k in list(res[0])[2:]}
for x in res: print(x["cusip"], x["bond"][:20].ljust(20), *[f'{x[k]:>14,.2f}' for k in list(res[0])[2:]])
print("TOTAL".ljust(30), *[f'{tot[k]:>14,.2f}' for k in tot])
