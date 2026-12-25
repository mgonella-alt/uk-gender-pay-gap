"""'So what' scenario, the same sum as the workbook's Scenario sheet: halve the gap at every employer whose median gap is 20% or more."""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
from clean import clean

THRESHOLD, CUT, YEAR = 20, 0.5, "2021/22"
d, _ = clean()
g = d[d.year == YEAR]
wide = g[g.median_gap >= THRESHOLD]
now, after = g.median_gap.mean(), (g.median_gap.sum() - CUT * wide.median_gap.sum()) / len(g)
print(f"{len(wide):,} of {len(g):,} employers ({len(wide) / len(g):.1%}) have a median gap of {THRESHOLD}% or more")
print(f"Halving those gaps takes the average employer gap from {now:.1f}% to {after:.1f}% ({after - now:+.1f} points, {1 - after / now:.0%} of it)")
top = wide.sector.value_counts()
for s in top.index[:4]:
    print(f"  {s}: {top[s]} employers, {top[s] / len(wide):.0%} of the wide-gap group")
