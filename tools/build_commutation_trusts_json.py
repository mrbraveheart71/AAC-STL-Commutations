"""Trustee statements of the month (zip of the 48 commutation-trust CSVs) -> commutation_trusts.json for the RMBS-STL dashboard (STL tab, 'Commutations' panel).
Usage: python build_commutation_trusts_json.py <dir with the extracted trustee CSVs> <out.json>
Per trust: party, trust, class balances (Class I is a $100 placeholder). Per bond (CUSIP of the ARS / A-3-L bond Ambac holds): risk retention (O-RR), standing sell order bonds
(legal documents, scaled by the trust factor) and MS II Class 2 (Ambac-owned ARS inventory). The dashboard adds Ambac's Clearwater units and splits exposure vs investments."""
import csv, glob, json, os, sys
d, out = sys.argv[1], sys.argv[2]
PARTY = [("nc-iii-", "Morgan Stanley I"), ("nc-iv-", "LibreMax 2013"), ("nc-ix-", "Angelo Gordon 2024"), ("nc-v-", "LibreMax 2018"), ("nc-vi-", "Goldman II"),
         ("nc-vii-", "Goldman III"), ("nc-viii-", "Goldman III"), ("ncv-", "Morgan Stanley II"), ("ncmslt-i-", "Goldman Sachs 2011"), ("ncslt-ii-", "Fortress 2011"),
         ("ncsmlt-ii-", "Fortress 2011"), ("ncslt-", "Goldman Sachs 2011")]
def party(fn):
    return next(p for k, p in PARTY if fn.startswith(k))
T, trusts, date = {}, [], None
for f in sorted(glob.glob(os.path.join(d, "*.CSV"))):
    fn = os.path.basename(f)[:-4]
    rows = list(csv.DictReader(open(f, encoding="utf-8-sig", errors="replace")))
    for r in rows: T[(fn[:-len("-12-02-2026")], r["Class"])] = (float(r["Ending Principal Balance"]), float(r["Ending Balance Factor"]))
    date = rows[0]["PaymentDate"]
    trusts.append({"party": party(fn), "trust": rows[0]["Deal Name"], "classes": [[r["Class"], r["CUSIP"], float(r["Ending Principal Balance"]), float(r["Ending Balance Factor"])] for r in rows]})
def o(*k): return round(sum(T[(x, "O-RR")][0] for x in k), 2)
def fc(k): return T[(k, "O-RR")][1]
# SSB: standing sell order bonds are 25,000 per trust (Angelo Gordon and LibreMax 2018), scaled by that trust's factor; Master 2003-AR-13..16 carry 50,000 (factor 1).
# Checked against the Nov-2026 trustee statements: O-RR originals (balance / factor) are round (1,323,750 / 382,500 / 1,783,750 / 1,618,750 / 841,250 / 1,573,750 ...), and 07-3 A-3-AR-7 held = O-RR + 25,000 x 0.99789916 + 25,000 x 1.0 exactly.
LM, AG = "nc-v-", "nc-ix-"
B = {  # cusip: name, O-RR trusts, [(SSB original, trust whose factor scales it or None)], Class 2 trust
 "63543NAN1": ("Master 2003-AR-13", ["nc-ix-ncmt-2003-ar-13"], [(50000, None)], None), "63543NAP6": ("Master 2003-AR-14", ["nc-ix-ncmt-2003-ar-14"], [(50000, None)], "ncv-ncmslt-2003-ar14"),
 "63543NAQ4": ("Master 2005-AR-15", ["nc-ix-ncmt-2005-ar-15"], [(50000, None)], None), "63543NAR2": ("Master 2005-AR-16", ["nc-ix-ncmt-2005-ar-16"], [(50000, None)], None),
 "63544BAB2": ("2007-3 A-3-L", ["nc-ix-2007-3-a-3-l"], [], None), "63544CAB0": ("2007-4 A-3-L", ["nc-ix-2007-4-a-3-l"], [], None),
 "63544DAG7": ("2007-3 A-3-AR-3", ["nc-v-2007-3-cl-a-3-ar-3-ct"], [(25000, "nc-v-2007-3-cl-a-3-ar-3-ct")], None), "63544DAH5": ("2007-3 A-3-AR-4", ["nc-v-2007-3-cl-a-3-ar-4-ct"], [(25000, "nc-v-2007-3-cl-a-3-ar-4-ct")], None),
 "63544DAJ1": ("2007-3 A-3-AR-5", [], [], "ncv-ncslt-2007-3-a-3-ar5"), "63544DAK8": ("2007-3 A-3-AR-6", [], [], "ncv-ncslt-2007-3-a3a6"),
 "63544DAL6": ("2007-3 A-3-AR-7", ["nc-ix-2007-3-a-3-ar-7", "nc-v-2007-3-cl-a-3-ar-7-ct"], [(25000, "nc-v-2007-3-cl-a-3-ar-7-ct"), (25000, "nc-ix-2007-3-a-3-ar-7")], None),
 "63544EAG5": ("2007-4 A-3-AR-3", ["nc-v-2007-4-cl-a-3-ar-3-ct"], [(25000, "nc-v-2007-4-cl-a-3-ar-3-ct")], None), "63544EAH3": ("2007-4 A-3-AR-4", ["nc-v-2007-4-cl-a-3-ar-4-ct"], [(25000, "nc-v-2007-4-cl-a-3-ar-4-ct")], None),
 "63544EAJ9": ("2007-4 A-3-AR-5", [], [], "ncv-ncslt-2007-4-a3a5"), "63544EAK6": ("2007-4 A-3-AR-6", [], [], "ncv-ncslt-2007-4-a3-ar6"),
 "63544EAL4": ("2007-4 A-3-AR-7", ["nc-ix-2007-4-a-3-ar-7", "nc-v-2007-4-cl-a-3-ar-7-ct"], [(25000, "nc-v-2007-4-cl-a-3-ar-7-ct"), (25000, "nc-ix-2007-4-a-3-ar-7")], None)}
BOUGHT = {"63543NAN1": 100000, "63543NAP6": 100000, "63544EAG5": 75000}   # 2026 purchases per Clearwater trading history (AG 2003-AR-13 / -14 at 96.0 in Feb; 2007-4 A-3-AR-3 75,000 at 96.0 on 12/22): update when Ambac buys
bonds = {}
for c, (nm, files, ssbs, c2) in B.items():
    bonds[c] = {"name": nm, "orr": o(*files) if files else 0.0, "ssb": round(sum(a * (fc(f) if f else 1.0) for a, f in ssbs), 2), "class2": T[(c2, "2-O")][0] if c2 else 0.0, "bought": BOUGHT.get(c, 0)}
json.dump({"as_of": date, "source": "Trustee statements of " + date + " (48 commutation trusts), Ambac Claims Commutation Check - Nov 2026 data; SSB per legal documents scaled by trust factor",
           "trusts": trusts, "bonds": bonds}, open(out, "w"), separators=(",", ":"))
print(len(trusts), "trusts,", len(bonds), "bonds ->", out)
