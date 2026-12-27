"""Compare recalculated Excel (base case) with engine results."""
import json, sys
from openpyxl import load_workbook
from companies import COMPANIES
from engine import run, NH
FC = list("GHIJK"); COLS=list("CDEFGHIJK")
lay = json.load(open("data/_layout.json"))
bad = 0
for c in COMPANIES:
    L = lay[c["slug"]]; r = run(c, "base")
    wb = load_workbook(f"{sys.argv[1]}/{c['slug']}.xlsx", data_only=True)
    M, D = wb["Model"], wb["Debt"]
    pairs = []
    for i,col in enumerate(COLS):
        pairs += [(f"rev {col}", M[f"{col}{L['rows']['rev']}"].value, r["revenue"][i]),
                  (f"ebitda {col}", M[f"{col}{L['rows']['ebitda']}"].value, r["ebitda"][i]),
                  (f"ni {col}", M[f"{col}{L['rows']['ni']}"].value, r["net_income"][i])]
    for k,col in enumerate(FC):
        pairs += [(f"cash {col}", M[f"{col}{L['rows']['cash']}"].value, r["cash"][k]),
                  (f"cfads {col}", M[f"{col}{L['rows']['cfads']}"].value, r["cfads"][k]),
                  (f"debt {col}", D[f"{col}{L['drow']['tc']}"].value, r["debt_close"][k]),
                  (f"lev {col}", D[f"{col}{L['drow']['lev']}"].value, r["net_lev"][k])]
    pairs.append(("minDSCR", D[f"C{L['sm']['min_dscr']}"].value, r["min_dscr"]))
    if c["kind"]=="investor":
        R = wb["Returns"]; pairs.append(("moic", R[f"C{L['ret']['moic']}"].value, r["moic"]))
    else:
        pairs.append(("ltv", D[f"C{L['sm']['ltv']}"].value, r["ltv"]))
    chk = wb["Checks"][f"C{L['checks_row']}"].value
    errs = [(n,a,b) for n,a,b in pairs if a is None or abs(a-b) > 1e-6]
    bad += len(errs)
    print(c["slug"], "ok" if not errs else errs[:5], "checks:", chk)
sys.exit(1 if bad else 0)
