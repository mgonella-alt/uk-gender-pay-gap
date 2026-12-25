"""Rebuild the dashboard (index.html) from data/. The Excel workbook has its own script: build_workbook.py."""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
import dash, p_paygap

spec = p_paygap.paygap()
out = Path(__file__).resolve().parent.parent / "index.html"
dash.render(spec, out)
links = ('<p style="margin-top:10px;font-size:.9rem"><a style="color:var(--accent);font-weight:650" href="excel/uk-gender-pay-gap.xlsx">Download the Excel workbook</a> &middot; '
         '<a style="color:var(--accent)" href="deck/uk-gender-pay-gap-findings.pdf">Findings deck (PDF)</a> &middot; '
         '<a style="color:var(--accent)" href="https://github.com/mgonella-alt/uk-gender-pay-gap">Code on GitHub</a></p>')
page = out.read_text(encoding="utf-8")
head, tail = page.split('<p class="lede">', 1)
out.write_text(head + '<p class="lede">' + tail.replace("</p>", "</p>\n  " + links, 1), encoding="utf-8")
print("Wrote", out)
for k in spec["views"]["All sectors"]["kpis"]:
    print(f"  {k[0]}: {k[1]} ({k[2]})")
for x in spec["insights"]:
    print(" -", x)
