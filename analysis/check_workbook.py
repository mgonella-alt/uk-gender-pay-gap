"""Compare the workbook's calculated values with an independent pandas calculation. Fails if any differ."""
from pathlib import Path
import sys
from openpyxl import load_workbook
sys.path.insert(0, str(Path(__file__).parent))
from clean import clean, YEARS, SIZES, SECTOR

d, _ = clean()
wb = load_workbook(Path(__file__).resolve().parent.parent / "excel" / "uk-gender-pay-gap.xlsx", data_only=True, read_only=False)
a = wb["Analysis"]; n = 0
def same(got, want, what, tol=6e-5):
    global n
    n += 1
    assert got is not None and abs(got - want) < tol, f"{what}: workbook {got}, pandas {want}"
col = {str(a.cell(r, 1).value): r for r in range(1, 120)}
heads = [r for r in range(1, 120) if str(a.cell(r, 1).value)[:3] in ("A. ", "B. ", "C. ", "D. ", "E. ")]
A, B, C, D, E = heads
for i, y in enumerate(YEARS):
    r, g = A + 2 + i, d[d.year == y]
    assert a.cell(r, 1).value == y
    prv, pub, f5 = g[g.type != "Public body"], g[g.type == "Public body"], g[g.all5 == "Yes"]
    want = [len(g), g.median_gap.median()/100, prv.median_gap.median()/100, pub.median_gap.median()/100, g.median_gap.mean()/100, (g.median_gap > 0).mean(), (g.median_gap == 0).mean(),
            (g.median_gap < 0).mean(), g.w_lower.mean()/100, g.w_lower_mid.mean()/100, g.w_upper_mid.mean()/100, g.w_top.mean()/100, f5.median_gap.median()/100, (g.late == "Yes").mean()]
    for j, v in enumerate(want): same(a.cell(r, 2 + j).value, v, f"{y} column {j}")
    for k in range(len(SECTOR)):
        rr = B + 2 + k
        same(a.cell(rr, 3 + i).value, g[g.section == a.cell(rr, 2).value].median_gap.median()/100, f"{y} {a.cell(rr, 1).value}")
    for k, s in enumerate(SIZES):
        same(a.cell(C + 2 + k, 2 + i).value, g[g["size"] == s].median_gap.median()/100, f"{y} {s}")
rank = [a.cell(E + 2 + i, 2).value for i in range(20)]
assert rank == sorted(rank) and len({a.cell(E + 2 + i, 1).value for i in range(20)}) == 20
g = d[d.year == "2021/22"]; hit = g.median_gap >= 20; s = wb["Scenario"]
same(s["B10"].value, hit.sum(), "scenario employers")
same(s["B13"].value, (g.median_gap.sum() - .5 * g.median_gap[hit].sum()) / len(g) / 100, "scenario average")
errs = [(w.title, c.coordinate, c.value) for w in wb if w.title != "Data" for row in w.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("#")]
assert not errs, errs
print(f"{n} workbook figures match pandas; no error cells")
w = wb["Dashboard"]
for r in w.iter_rows(min_row=4, max_row=8, values_only=True): print([v for v in r if v is not None])
for r in s.iter_rows(min_row=9, max_row=15, max_col=2, values_only=True): print(r)
