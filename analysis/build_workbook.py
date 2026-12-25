"""Build excel/uk-gender-pay-gap-rebuilt.xlsx: every figure outside the Data, Lookups and Notes sheets is a live Excel formula.
The published uk-gender-pay-gap.xlsx is this file plus the Pivot sheet (PivotTable and slicers), added in Excel.
analysis/check_workbook.py compares the published workbook with pandas."""
from pathlib import Path
import re, sys
import numpy as np, pandas as pd, xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell as rc, xl_col_to_name as cn
sys.path.insert(0, str(Path(__file__).parent))
from clean import clean, YEARS, SIZES, SECTOR, OFFICIAL, SMALL, QCOLS

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "excel" / "uk-gender-pay-gap-rebuilt.xlsx"
NAVY, BLUE, ORANGE, GREEN, GREY, LIGHT, INK2 = "#16213A", "#257DE0", "#F47230", "#00B894", "#B9BEC7", "#F3F5F8", "#5F6670"
DEMO = "TESCO STORES LIMITED"
d, log = clean(write_log=True)

wb = xlsxwriter.Workbook(OUT, {"nan_inf_to_errors": False})
wb.set_properties({"title": "UK gender pay gap 2017/18 to 2021/22", "author": "Michael Gonella", "subject": "Data analytics portfolio"})
wb.set_calc_mode("auto")
wb.formats[0].set_font_name("Arial"); wb.formats[0].set_font_size(10)
_c = {}
def F(**k):
    key = tuple(sorted(k.items()))
    if key not in _c:
        _c[key] = wb.add_format({"font_name": "Arial", "font_size": 10, **k})
    return _c[key]
H1 = F(bold=True, font_size=18, font_color=NAVY); H2 = F(bold=True, font_size=12, font_color=NAVY)
NOTE = F(font_color=INK2, italic=True); TXT = F(); WRAP = F(text_wrap=True, valign="top")
HEAD = F(bold=True, font_color="#FFFFFF", bg_color=NAVY, text_wrap=True, valign="vcenter", align="center")
HEADL = F(bold=True, font_color="#FFFFFF", bg_color=NAVY, text_wrap=True, valign="vcenter")
PCT, INT = F(num_format="0.0%"), F(num_format="#,##0")
PP = F(num_format='+0.0" pts";-0.0" pts";0.0" pts"')
INPUT = F(bg_color="#FFFF00", font_color="#0000FF", bold=True, border=1, align="center", valign="vcenter", font_size=12)
INPUTP = F(bg_color="#FFFF00", font_color="#0000FF", bold=True, border=1, align="center", num_format="0%")

S = {n: wb.add_worksheet(n) for n in ["README", "Dashboard", "Analysis", "Scenario", "Employer lookup", "Data", "Lookups", "Notes"]}
for n, w in S.items():
    w.hide_gridlines(2)
for n, c in {"README": NAVY, "Dashboard": BLUE, "Analysis": GREEN, "Scenario": ORANGE, "Employer lookup": ORANGE, "Data": GREY, "Lookups": GREY, "Notes": GREY}.items():
    S[n].set_tab_color(c)

# ---------------------------------------------------------------- Data
w = S["Data"]; w.hide_gridlines(0)
cols = [("Employer ID", "employer_id", 11, INT), ("Employer", "employer", 46, TXT), ("Year", "year", 10, TXT), ("Section", "section", 9, TXT), ("Sector", "sector", 26, TXT),
        ("Type", "type", 20, TXT), ("Size", "size", 16, TXT), ("Mean gap", "mean_gap", 11, PCT), ("Median gap", "median_gap", 12, PCT),
        ("Women lower quarter", "w_lower", 13, PCT), ("Women lower middle", "w_lower_mid", 13, PCT), ("Women upper middle", "w_upper_mid", 13, PCT),
        ("Women top quarter", "w_top", 13, PCT), ("Late", "late", 8, TXT), ("All five years", "all5", 11, TXT)]
x = d.copy()
for c in ["mean_gap", "median_gap"] + QCOLS:
    x[c] = (x[c] / 100).round(5)
rows = [[None if (isinstance(v, float) and np.isnan(v)) else v for v in r] for r in x[[c[1] for c in cols]].astype(object).values.tolist()]
N = len(rows)
w.add_table(0, 0, N, len(cols) - 1, {"name": "tblPay", "style": "Table Style Light 1", "data": rows,
            "columns": [{"header": c[0], "format": c[3]} for c in cols]})
for j, c in enumerate(cols):
    w.set_column(j, j, c[2], c[3])
w.set_row(0, 30, F(text_wrap=True, bold=True)); w.freeze_panes(1, 2)

# ---------------------------------------------------------------- Lookups
w = S["Lookups"]
w.write(0, 0, "Lookups", H1); w.write(1, 0, "Lists behind the drop-downs and the sector names. Sections follow the UK SIC 2007 industry codes.", NOTE)
order = [l for l in SECTOR if l not in SMALL] + SMALL
w.add_table(3, 0, 3 + len(order), 2, {"name": "tblSector", "style": "Table Style Light 1", "columns": [{"header": "Letter"}, {"header": "Sector name"}, {"header": "Official section"}],
            "data": [[l, SECTOR[l], OFFICIAL[l]] for l in order]})
w.add_table(3, 4, 3 + len(YEARS), 5, {"name": "tblYear", "style": "Table Style Light 1", "columns": [{"header": "Reporting year"}, {"header": "Pay snapshot"}],
            "data": [[y, f"31 March / 5 April {y[:4]}"] for y in YEARS]})
w.add_table(3, 7, 3 + len(SIZES), 7, {"name": "tblSize", "style": "Table Style Light 1", "columns": [{"header": "Employer size"}], "data": [[s] for s in SIZES]})
pick = ["All sectors"] + sorted(SECTOR[l] for l in order if l not in SMALL)
w.add_table(3, 9, 3 + len(pick), 9, {"name": "tblPick", "style": "Table Style Light 1", "columns": [{"header": "Sector drop-down"}], "data": [[p] for p in pick]})
for a, b in [(0, 8), (1, 28), (2, 58), (4, 16), (5, 26), (7, 18), (9, 28)]:
    w.set_column(a, a, b)

# ---------------------------------------------------------------- Names
wb.define_name("SelYear", "=Dashboard!$C$4"); wb.define_name("SelSector", "=Dashboard!$G$4")
wb.define_name("PrevYear", '=Analysis!$C$4')
T = lambda c: f"tblPay[{c}]"
INSEC = f'((SelSector="All sectors")+({T("Sector")}=SelSector))'

# ---------------------------------------------------------------- Analysis
w = S["Analysis"]
w.write(0, 0, "Analysis", H1)
w.write(1, 0, "Live formulas on the Data table. Change the year or sector on the Dashboard sheet and the selected-year columns follow.", NOTE)
w.write(2, 0, "Selected year", TXT); w.write_formula(2, 2, "=SelYear", F(bold=True))
w.write(3, 0, "Year before", TXT); w.write_formula(3, 2, '=IFERROR(INDEX(tblYear[Reporting year],MATCH(SelYear,tblYear[Reporting year],0)-1),"none")', F(bold=True))
w.set_column(0, 0, 27); w.set_column(1, 20, 12.5)
# A. by year
R = 5
w.write(R, 0, "A. By reporting year: all employers", H2)
ah = ["Year", "Employers", "Median gap: all", "Median gap: private or voluntary", "Median gap: public bodies", "Mean of employers' median gaps", "Men paid more", "No gap", "Women paid more",
      "Women in lowest-paid quarter", "Women in lower-middle", "Women in upper-middle", "Women in top-paid quarter", "Median gap: same employers, all five years", "Filed late"]
for j, h in enumerate(ah): w.write(R + 1, j, h, HEAD if j else HEADL)
w.set_row(R + 1, 58)
AY = R + 2
for i, y in enumerate(YEARS):
    r = AY + i; A = f"$A{r+1}"
    w.write_formula(r, 0, f"=INDEX(tblYear[Reporting year],{i+1})", TXT)
    w.write_formula(r, 1, f"=COUNTIFS({T('Year')},{A})", INT)
    w.write_array_formula(r, 2, r, 2, f"{{=MEDIAN(IF({T('Year')}={A},{T('Median gap')}))}}", PCT)
    w.write_array_formula(r, 3, r, 3, f"{{=MEDIAN(IF(({T('Year')}={A})*({T('Type')}=\"Private or voluntary\"),{T('Median gap')}))}}", PCT)
    w.write_array_formula(r, 4, r, 4, f"{{=MEDIAN(IF(({T('Year')}={A})*({T('Type')}=\"Public body\"),{T('Median gap')}))}}", PCT)
    w.write_formula(r, 5, f"=AVERAGEIFS({T('Median gap')},{T('Year')},{A})", PCT)
    for j, op in [(6, ">0"), (7, "=0"), (8, "<0")]:
        crit = '0' if op == "=0" else f'"{op}"'
        w.write_formula(r, j, f"=COUNTIFS({T('Year')},{A},{T('Median gap')},{crit})/$B{r+1}", PCT)
    for j, q in enumerate(["Women lower quarter", "Women lower middle", "Women upper middle", "Women top quarter"]):
        w.write_formula(r, 9 + j, f"=AVERAGEIFS({T(q)},{T('Year')},{A})", PCT)
    w.write_array_formula(r, 13, r, 13, f"{{=MEDIAN(IF(({T('Year')}={A})*({T('All five years')}=\"Yes\"),{T('Median gap')}))}}", PCT)
    w.write_formula(r, 14, f"=COUNTIFS({T('Year')},{A},{T('Late')},\"Yes\")/$B{r+1}", PCT)
r = AY + 5
w.write(r, 0, "Total reports", F(bold=True, top=1)); w.write_formula(r, 1, f"=SUM(B{AY+1}:B{AY+5})", F(bold=True, top=1, num_format="#,##0"))
w.write(r, 2, "Check against Data rows:", NOTE); w.write_formula(r, 4, f'=IF(B{r+1}=ROWS(tblPay[Year]),"OK","CHECK")', F(bold=True))
# B. sector
B0 = AY + 8
w.write(B0, 0, "B. Median gap by sector", H2)
bh = ["Sector", "Letter"] + YEARS + ["Selected year", "Employers, selected year", "Women in top-paid quarter, selected year", "Women in lowest-paid quarter, selected year", "Change 2017/18 to 2021/22 (points)", "Sort key"]
for j, h in enumerate(bh): w.write(B0 + 1, j, h, HEAD if j else HEADL)
w.set_row(B0 + 1, 58)
BS = B0 + 2; nsec = len(order); nrank = nsec - len(SMALL)
for i, l in enumerate(order):
    r = BS + i; K = f"$B{r+1}"
    w.write_formula(r, 1, f"=INDEX(tblSector[Letter],{i+1})", F(align="center"))
    w.write_formula(r, 0, f"=INDEX(tblSector[Sector name],MATCH({K},tblSector[Letter],0))", TXT)
    for j in range(5):
        w.write_array_formula(r, 2 + j, r, 2 + j, f"{{=MEDIAN(IF(({T('Year')}={cn(2+j)}${B0+2})*({T('Section')}={K}),{T('Median gap')}))}}", PCT)
    w.write_formula(r, 7, f"=INDEX(C{r+1}:G{r+1},MATCH(SelYear,$C${B0+2}:$G${B0+2},0))", F(num_format="0.0%", bold=True))
    w.write_formula(r, 8, f"=COUNTIFS({T('Year')},SelYear,{T('Section')},{K})", INT)
    w.write_formula(r, 9, f'=IFERROR(AVERAGEIFS({T("Women top quarter")},{T("Year")},SelYear,{T("Section")},{K}),"")', PCT)
    w.write_formula(r, 10, f'=IFERROR(AVERAGEIFS({T("Women lower quarter")},{T("Year")},SelYear,{T("Section")},{K}),"")', PCT)
    w.write_formula(r, 11, f"=(G{r+1}-C{r+1})*100", PP)
    if i < nrank: w.write_formula(r, 12, f"=H{r+1}+ROW()/10^9", F(num_format="0.000000", font_color=INK2))
    else: w.write(r, 12, "under 30", NOTE)
w.conditional_format(BS, 2, BS + nsec - 1, 6, {"type": "2_color_scale", "min_color": "#FFFFFF", "max_color": "#F9A477", "min_type": "num", "min_value": 0, "max_type": "num", "max_value": 0.25})
w.conditional_format(BS, 9, BS + nsec - 1, 9, {"type": "data_bar", "bar_color": "#9CC4F2", "bar_solid": True, "min_type": "num", "min_value": 0, "max_type": "num", "max_value": 1})
w.write(BS + nsec, 0, "The sort key adds a tiny row number so that tied sectors keep separate ranks. Households and Extraterritorial bodies have under 30 employers a year, so they are not ranked.", NOTE)
# C. size
C0 = BS + nsec + 3
w.write(C0, 0, "C. Median gap by employer size", H2)
for j, h in enumerate(["Employer size"] + YEARS + ["Selected year", "Employers, selected year"]): w.write(C0 + 1, j, h, HEAD if j else HEADL)
w.set_row(C0 + 1, 32); CS = C0 + 2
for i, s in enumerate(SIZES):
    r = CS + i
    w.write_formula(r, 0, f"=INDEX(tblSize[Employer size],{i+1})", TXT)
    for j in range(5):
        w.write_array_formula(r, 1 + j, r, 1 + j, f"{{=MEDIAN(IF(({T('Year')}={cn(1+j)}${C0+2})*({T('Size')}=$A{r+1}),{T('Median gap')}))}}", PCT)
    w.write_formula(r, 6, f"=INDEX(B{r+1}:F{r+1},MATCH(SelYear,$B${C0+2}:$F${C0+2},0))", F(num_format="0.0%", bold=True))
    w.write_formula(r, 7, f"=COUNTIFS({T('Year')},SelYear,{T('Size')},$A{r+1})", INT)
w.conditional_format(CS, 1, CS + 6, 5, {"type": "2_color_scale", "min_color": "#FFFFFF", "max_color": "#F9A477", "min_type": "num", "min_value": 0, "max_type": "num", "max_value": 0.15})
# D. selected sector
D0 = CS + len(SIZES) + 2
w.write(D0, 0, "D. Selected sector against all employers", H2)
for j, h in enumerate(["Year", "Selected sector", "All employers", "Employers in selection"]): w.write(D0 + 1, j, h, HEAD if j else HEADL)
w.set_row(D0 + 1, 32); DS = D0 + 2
for i in range(5):
    r = DS + i
    w.write_formula(r, 0, f"=A{AY+i+1}", TXT)
    w.write_array_formula(r, 1, r, 1, f"{{=MEDIAN(IF(({T('Year')}=$A{r+1})*{INSEC},{T('Median gap')}))}}", PCT)
    w.write_formula(r, 2, f"=C{AY+i+1}", PCT)
    w.write_formula(r, 3, f'=IF(SelSector="All sectors",B{AY+i+1},COUNTIFS({T("Year")},$A{r+1},{T("Sector")},SelSector))', INT)
for j, h in enumerate(["Pay quarter, selected year", "Women", "Men"]): w.write(D0 + 1, 5 + j, h, HEAD)
for i, (lab, q) in enumerate([("Lowest-paid", "Women lower quarter"), ("Lower-middle", "Women lower middle"), ("Upper-middle", "Women upper middle"), ("Top-paid", "Women top quarter")]):
    r = DS + i
    w.write(r, 5, lab, TXT)
    w.write_formula(r, 6, f'=IF(SelSector="All sectors",AVERAGEIFS({T(q)},{T("Year")},SelYear),AVERAGEIFS({T(q)},{T("Year")},SelYear,{T("Sector")},SelSector))', PCT)
    w.write_formula(r, 7, f"=1-G{r+1}", PCT)
# E. chart feed: sectors sorted
E0 = DS + 7
w.write(E0, 0, "E. Sectors ranked for the selected year (feeds the dashboard chart)", H2)
for j, h in enumerate(["Sector", "Median gap", "Rank", "Selected sector"]): w.write(E0 + 1, j, h, HEAD if j else HEADL)
ES = E0 + 2; key = f"$M${BS+1}:$M${BS+nrank}"
for i in range(nrank):
    r = ES + i
    w.write_formula(r, 2, f"=ROWS(C${ES+1}:C{r+1})", INT)
    w.write_formula(r, 0, f"=INDEX($A${BS+1}:$A${BS+nrank},MATCH(SMALL({key},C{r+1}),{key},0))", TXT)
    w.write_formula(r, 1, f"=INDEX($H${BS+1}:$H${BS+nrank},MATCH(SMALL({key},C{r+1}),{key},0))", PCT)
    w.write_formula(r, 3, f'=IF(A{r+1}=SelSector,B{r+1},0)', F(num_format='0.0%;-0.0%;""'))
w.freeze_panes(0, 1)

# ---------------------------------------------------------------- Dashboard
w = S["Dashboard"]
w.set_column(0, 0, 2); w.set_column(1, 12, 12.5); w.set_column(13, 13, 2)
w.merge_range("B1:M1", "UK gender pay gap: how far apart, and where?", F(bold=True, font_size=20, font_color=NAVY, valign="vcenter")); w.set_row(0, 32)
w.merge_range("B2:M2", "Hourly pay gap reported by employers (mostly 250+ staff). A gap of 10% means the median woman earns 90p for every £1 the median man earns.", F(font_color=INK2, valign="vcenter")); w.set_row(1, 18)
w.set_row(2, 6); w.set_row(3, 26)
w.write("B4", "Pick a year", F(bold=True, align="right", valign="vcenter")); w.merge_range("C4:D4", "2021/22", INPUT)
w.write("F4", "and a sector", F(bold=True, align="right", valign="vcenter")); w.merge_range("G4:I4", "All sectors", INPUT)
w.merge_range("J4:M4", "  yellow cells are the controls", F(font_color=INK2, italic=True, valign="vcenter"))
w.data_validation("C4", {"validate": "list", "source": f"=Lookups!$E$5:$E${4+len(YEARS)}", "input_title": "Reporting year", "input_message": "Choose a year"})
w.data_validation("G4", {"validate": "list", "source": f"=Lookups!$J$5:$J${4+len(pick)}", "input_title": "Sector", "input_message": "Choose a sector or All sectors"})
w.set_row(4, 8)
sel = f"MATCH(SelYear,Analysis!$A${DS+1}:$A${DS+5},0)"
med = f"INDEX(Analysis!$B${DS+1}:$B${DS+5},{sel})"
cnt = f"INDEX(Analysis!$D${DS+1}:$D${DS+5},{sel})"
prev = f"INDEX(Analysis!$B${DS+1}:$B${DS+5},{sel}-1)"
men = f'IF(SelSector="All sectors",COUNTIFS({T("Year")},SelYear,{T("Median gap")},">0"),COUNTIFS({T("Year")},SelYear,{T("Median gap")},">0",{T("Sector")},SelSector))/{cnt}'
kp = [("B", "D", "Typical (median) pay gap", "=" + med, "0.0%", f'=IF(PrevYear="none","first year reported",TEXT(ABS(({med}-{prev})*100),"0.0")&IF({med}>{prev}," pts up on ",IF({med}<{prev}," pts down on "," pts change on "))&PrevYear)'),
      ("E", "G", "Employers reporting", "=" + cnt, "#,##0", '=IF(SelYear="2019/20","enforcement paused: many did not report","in the selected year and sector")'),
      ("H", "J", "Employers where men are paid more", "=" + men, "0.0%", "share with a median gap above zero"),
      ("K", "M", "Women in the top-paid quarter", f"=Analysis!$G${DS+4}", "0.0%", f'="against "&TEXT(Analysis!$G${DS+1},"0.0%")&" of the lowest-paid quarter"')]
for a, b, lab, f, nf, note in kp:
    w.merge_range(f"{a}6:{b}6", lab, F(bold=True, font_color=INK2, bg_color=LIGHT, indent=1, valign="vcenter", left=5, left_color=BLUE))
    w.merge_range(f"{a}7:{b}7", "", F(bold=True, font_size=24, font_color=NAVY, bg_color=LIGHT, num_format=nf, align="left", indent=1, valign="vcenter", left=5, left_color=BLUE))
    w.write_formula(f"{a}7", f, F(bold=True, font_size=24, font_color=NAVY, bg_color=LIGHT, num_format=nf, align="left", indent=1, valign="vcenter", left=5, left_color=BLUE))
    nfm = F(font_color=INK2, bg_color=LIGHT, indent=1, font_size=9, valign="vcenter", left=5, left_color=BLUE)
    w.merge_range(f"{a}8:{b}8", "", nfm)
    (w.write_formula if note.startswith("=") else w.write)(f"{a}8", note, nfm)
w.set_row(5, 20); w.set_row(6, 38); w.set_row(7, 18); w.set_row(8, 8)
w.conditional_format("B7:D7", {"type": "formula", "criteria": "=$B$7>=0.2", "format": wb.add_format({"font_color": "#C23435"})})
w.conditional_format("B7:D7", {"type": "formula", "criteria": "=$B$7<=0.05", "format": wb.add_format({"font_color": "#006C10"})})

FT = {"name": "Arial", "size": 9, "color": INK2}
def style(c, title, size, axis="y", legend=True, mn=None, mx=None):
    c.set_title({"name": title, "name_font": {"name": "Arial", "size": 12, "bold": True, "color": NAVY}, "overlay": False, "layout": {"x": 0.02, "y": 0.025}})
    c.set_size(size); c.set_chartarea({"border": {"color": "#D9DCE1"}, "fill": {"color": "#FFFFFF"}})
    c.set_legend({"position": "bottom", "font": FT} if legend else {"none": True})
W2 = 556; HH = 330
ch = wb.add_chart({"type": "line"})
for col, nm, colr in [("C", "All employers", NAVY), ("D", "Private or voluntary", BLUE), ("E", "Public bodies", ORANGE)]:
    ch.add_series({"name": nm, "categories": f"=Analysis!$A${AY+1}:$A${AY+5}", "values": f"=Analysis!${col}${AY+1}:${col}${AY+5}", "line": {"color": colr, "width": 2.25},
                   "marker": {"type": "circle", "size": 6, "fill": {"color": colr}, "border": {"color": "#FFFFFF"}},
                   "data_labels": {"value": True, "position": "below" if col == "D" else "above", "num_format": "0.0%", "font": {**FT, "color": colr}} })
style(ch, "Median pay gap by year, all sectors", {"width": W2, "height": HH})
ch.set_y_axis({"num_format": "0%", "min": 0, "max": 0.2, "major_unit": 0.05, "major_gridlines": {"visible": True, "line": {"color": "#E5E7EB"}}, "num_font": FT, "line": {"none": True}})
ch.set_x_axis({"num_font": FT, "line": {"color": "#C2C2C2"}})
w.insert_chart("B10", ch, {"object_position": 2, "description": "Line chart of median pay gap by reporting year for all, private and public employers"})
ch = wb.add_chart({"type": "bar"})
ch.add_series({"name": "Median gap", "categories": f"=Analysis!$A${ES+1}:$A${ES+nrank}", "values": f"=Analysis!$B${ES+1}:$B${ES+nrank}", "fill": {"color": BLUE}, "gap": 45, "overlap": 100,
               "data_labels": {"value": True, "num_format": "0.0%", "font": FT}})
ch.add_series({"name": "Selected sector", "categories": f"=Analysis!$A${ES+1}:$A${ES+nrank}", "values": f"=Analysis!$D${ES+1}:$D${ES+nrank}", "fill": {"color": ORANGE}, "gap": 45})
style(ch, "Median pay gap by sector, selected year", {"width": W2, "height": HH * 2 + 10}, legend=False)
ch.set_y_axis({"num_font": FT, "line": {"color": "#C2C2C2"}, "label_position": "low", "interval_unit": 1})
ch.set_x_axis({"num_format": "0%", "major_gridlines": {"visible": True, "line": {"color": "#E5E7EB"}}, "num_font": FT, "line": {"none": True}, "min": 0, "max": 0.3})
w.insert_chart("H10", ch, {"object_position": 2, "description": "Bar chart ranking sectors by median pay gap"})
ch = wb.add_chart({"type": "column", "subtype": "percent_stacked"})
for col, nm, colr in [("G", "Women", ORANGE), ("H", "Men", GREY)]:
    ch.add_series({"name": nm, "categories": f"=Analysis!$F${DS+1}:$F${DS+4}", "values": f"=Analysis!${col}${DS+1}:${col}${DS+4}", "fill": {"color": colr}, "gap": 50,
                   "data_labels": {"value": True, "num_format": "0%", "font": {**FT, "color": "#191919", "bold": True}}})
style(ch, "Who is in each pay quarter, selected year and sector", {"width": W2, "height": HH})
ch.set_y_axis({"num_format": "0%", "major_gridlines": {"visible": True, "line": {"color": "#E5E7EB"}}, "num_font": FT, "line": {"none": True}})
ch.set_x_axis({"num_font": FT, "line": {"color": "#C2C2C2"}})
w.insert_chart("B27", ch, {"object_position": 2, "description": "Stacked columns of women and men in each pay quarter"})
ch = wb.add_chart({"type": "column"})
ch.add_series({"name": "Median gap", "categories": f"=Analysis!$A${CS+1}:$A${CS+6}", "values": f"=Analysis!$G${CS+1}:$G${CS+6}", "fill": {"color": BLUE}, "gap": 60,
               "data_labels": {"value": True, "num_format": "0.0%", "font": FT}})
style(ch, "Median pay gap by employer size, selected year, all sectors", {"width": W2, "height": HH}, legend=False)
ch.set_y_axis({"num_format": "0%", "min": 0, "major_gridlines": {"visible": True, "line": {"color": "#E5E7EB"}}, "num_font": FT, "line": {"none": True}})
ch.set_x_axis({"num_font": FT, "line": {"color": "#C2C2C2"}})
w.insert_chart("B44", ch, {"object_position": 2, "description": "Columns of median pay gap by employer size band"})
ch = wb.add_chart({"type": "line"})
for col, nm, colr in [("C", "All employers", GREY), ("B", "Selected sector", ORANGE)]:
    ch.add_series({"name": nm, "categories": f"=Analysis!$A${DS+1}:$A${DS+5}", "values": f"=Analysis!${col}${DS+1}:${col}${DS+5}", "line": {"color": colr, "width": 2.25},
                   "marker": {"type": "circle", "size": 6, "fill": {"color": colr}, "border": {"color": "#FFFFFF"}},
                   **({"data_labels": {"value": True, "position": "above", "num_format": "0.0%", "font": {**FT, "color": colr}}} if col == "B" else {})})
style(ch, "Selected sector against all employers (pick a sector above)", {"width": W2, "height": HH})
ch.set_y_axis({"num_format": "0%", "min": 0, "major_gridlines": {"visible": True, "line": {"color": "#E5E7EB"}}, "num_font": FT, "line": {"none": True}})
ch.set_x_axis({"num_font": FT, "line": {"color": "#C2C2C2"}})
w.insert_chart("H44", ch, {"object_position": 2, "description": "Line chart comparing the selected sector with all employers"})
w.write("B61", "Source: Gender Pay Gap Service (gender-pay-gap.service.gov.uk), Open Government Licence v3.0, via TidyTuesday 28 June 2022. Michael Gonella, Data Analytics Portfolio.", NOTE)
w.set_landscape(); w.set_paper(9); w.fit_to_pages(1, 1); w.print_area("A1:N61"); w.set_margins(0.3, 0.3, 0.3, 0.3); w.center_horizontally()

# ---------------------------------------------------------------- Scenario
w = S["Scenario"]; w.set_column(0, 0, 54); w.set_column(1, 1, 16); w.set_column(2, 6, 17)
w.write(0, 0, "Scenario: what if the widest gaps were cut?", H1)
w.write(1, 0, "Change the yellow cells. Assumes every employer below the threshold stays exactly as it is.", NOTE)
w.write(3, 0, "Reporting year", TXT); w.write(3, 1, "2021/22", INPUT)
w.data_validation(3, 1, 3, 1, {"validate": "list", "source": f"=Lookups!$E$5:$E${4+len(YEARS)}"})
w.write(4, 0, "Act on employers with a median gap of at least", TXT); w.write(4, 1, 0.2, INPUTP)
w.write(5, 0, "Cut their gap by", TXT); w.write(5, 1, 0.5, INPUTP)
for r in (4, 5): w.data_validation(r, 1, r, 1, {"validate": "decimal", "criteria": "between", "minimum": 0, "maximum": 1, "error_message": "Enter a percentage between 0% and 100%"})
w.write(7, 0, "Result", HEADL); w.write(7, 1, "Value", HEAD)
Y, TH, CUT = "$B$4", "$B$5", "$B$6"
ge = f'">="&{TH}'
res = [("Employers reporting", f"=COUNTIFS({T('Year')},{Y})", INT), ("Employers at or above the threshold", f"=COUNTIFS({T('Year')},{Y},{T('Median gap')},{ge})", INT),
       ("Share of all employers", "=B10/B9", PCT), ("Average employer gap now (mean of median gaps)", f"=AVERAGEIFS({T('Median gap')},{T('Year')},{Y})", PCT),
       ("Average employer gap after the cut", f"=(SUMIFS({T('Median gap')},{T('Year')},{Y})-{CUT}*SUMIFS({T('Median gap')},{T('Year')},{Y},{T('Median gap')},{ge}))/B9", PCT),
       ("Change (points)", "=(B13-B12)*100", PP), ("Share of today's average gap removed", "=1-B13/B12", PCT)]
for i, (a, f, nf) in enumerate(res):
    w.write(8 + i, 0, a, TXT); w.write_formula(8 + i, 1, f, nf)
w.write(17, 0, "Where those employers are", H2)
for j, h in enumerate(["Sector", "Employers", "At or above threshold", "Share of sector", "Share of all wide-gap employers"]): w.write(18, j, h, HEAD if j else HEADL)
w.set_row(18, 32)
for i in range(nsec):
    r = 19 + i
    w.write_formula(r, 0, f"=INDEX(tblSector[Sector name],{i+1})", TXT)
    w.write_formula(r, 1, f"=COUNTIFS({T('Year')},{Y},{T('Sector')},$A{r+1})", INT)
    w.write_formula(r, 2, f"=COUNTIFS({T('Year')},{Y},{T('Sector')},$A{r+1},{T('Median gap')},{ge})", INT)
    w.write_formula(r, 3, f'=IF(B{r+1}=0,"",C{r+1}/B{r+1})', PCT); w.write_formula(r, 4, f"=C{r+1}/C${20+nsec}", PCT)
r = 19 + nsec; TOT = dict(bold=True, top=1)
w.write(r, 0, "Total", F(**TOT))
for j in (1, 2): w.write_formula(r, j, f"=SUM({cn(j)}20:{cn(j)}{r})", F(num_format="#,##0", **TOT))
w.write_formula(r, 3, f"=C{r+1}/B{r+1}", F(num_format="0.0%", **TOT)); w.write_formula(r, 4, f"=SUM(E20:E{r})", F(num_format="0.0%", **TOT))
w.conditional_format(19, 3, 18 + nsec, 3, {"type": "data_bar", "bar_color": "#F9A477", "bar_solid": True, "min_type": "num", "min_value": 0, "max_type": "num", "max_value": 1})

# ---------------------------------------------------------------- Employer lookup (dynamic arrays; values cached from pandas until Excel recalculates)
w = S["Employer lookup"]; w.set_column(0, 0, 54); w.set_column(1, 8, 15)
w.write(0, 0, "Employer lookup", H1)
w.write(1, 0, "Needs Excel 2021 or Microsoft 365: these formulas use XLOOKUP, LET, FILTER, SORT, UNIQUE and SEQUENCE. The other sheets work in any recent version.", NOTE)
w.write(3, 0, "Type an employer's name as it appears on the Data sheet", TXT); w.merge_range(3, 1, 3, 3, DEMO, INPUT)
me = x[x.employer == DEMO].sort_values("year"); last = me.iloc[-1]
def modern(f):
    """Add the prefixes Excel stores in the file for its newer functions; without them it shows #NAME?."""
    f = re.sub(r"(?<![\w.])(FILTER|SORT)\(", r"_xlfn._xlws.\1(", f)
    return re.sub(r"(?<![\w.])(LET|XLOOKUP|UNIQUE|SEQUENCE)\(", r"_xlfn.\1(", f)
def one(r, lab, f, val, nf):
    w.write(r, 0, lab, TXT); w.write_dynamic_array_formula(r, 1, r, 1, modern(f), nf, val)
E_, ID = "$B$4", "$B$5"
one(4, "Employer ID", f'=XLOOKUP({E_},{T("Employer")},{T("Employer ID")},"Not found",0,-1)', int(last.employer_id), F(num_format="0", align="right"))
one(5, "Sector", f'=XLOOKUP({ID},{T("Employer ID")},{T("Sector")},"",0,-1)', last.sector, F(align="right"))
one(6, "Employer size, latest report", f'=XLOOKUP({ID},{T("Employer ID")},{T("Size")},"",0,-1)', last["size"], F(align="right"))
one(7, "Latest median gap", f'=XLOOKUP({ID},{T("Employer ID")},{T("Median gap")},"",0,-1)', float(last.median_gap), PCT)
sm = float(x[(x.sector == last.sector) & (x.year == last.year)].median_gap.median())
one(8, "Typical gap in its sector, same year", f'=LET(_xlpm.yr,XLOOKUP({ID},{T("Employer ID")},{T("Year")},"",0,-1),IFERROR(MEDIAN(FILTER({T("Median gap")},({T("Year")}=_xlpm.yr)*({T("Sector")}=$B$6))),""))', sm, PCT)
diff = float(last.median_gap) - sm
one(9, "Verdict", '=LET(_xlpm.d,($B$8-$B$9)*100,IFERROR(IF(ABS(_xlpm.d)<0.05,"In line with its sector",TEXT(ABS(_xlpm.d),"0.0")&" points "&IF(_xlpm.d>0,"wider","narrower")&" than its sector"),""))',
    f"{abs(diff)*100:.1f} points {'wider' if diff > 0 else 'narrower'} than its sector", F(bold=True))
w.write(11, 0, "Its reports, year by year", H2)
for j, h in enumerate(["Year", "Median gap", "Mean gap", "Women in top-paid quarter", "Women in lowest-paid quarter"]): w.write(12, j, h, HEAD if j else HEADL)
w.set_row(12, 32)
hist = me[["year", "median_gap", "mean_gap", "w_top", "w_lower"]].values.tolist()
def spill(r, c, f, vals, fmts):
    """Dynamic array formula plus the cached spill values, so viewers that cannot calculate it still show numbers."""
    w.write_dynamic_array_formula(r, c, r + len(vals) - 1, c + len(vals[0]) - 1, modern(f), fmts[0], vals[0][0])
    for i, row in enumerate(vals):
        for j, v in enumerate(row):
            if i or j:
                (w.write_string if isinstance(v, str) else w.write_number)(r + i, c + j, v, fmts[j])
spill(13, 0, f'=SORT(FILTER(CHOOSE({{1,2,3,4,5}},{T("Year")},{T("Median gap")},{T("Mean gap")},{T("Women top quarter")},{T("Women lower quarter")}),{T("Employer ID")}={ID},"No reports"),1)', hist, [TXT, PCT, PCT, PCT, PCT])
w.write(20, 0, "Ten widest median gaps among employers with 5,000+ staff", H2); w.write(21, 0, "Follows the year picked on the Dashboard. These are the figures the employers reported.", NOTE)
for j, h in enumerate(["Employer", "Sector", "Median gap"]): w.write(22, j, h, HEAD if j else HEADL)
big = x[(x.year == "2021/22") & x["size"].isin(["5,000 to 19,999", "20,000 or more"])].sort_values("median_gap", ascending=False, kind="stable").head(10)
big = big[["employer", "sector", "median_gap"]].values.tolist()
spill(23, 0, f'=LET(_xlpm.t,FILTER(CHOOSE({{1,2,3}},{T("Employer")},{T("Sector")},{T("Median gap")}),({T("Year")}=SelYear)*(({T("Size")}="5,000 to 19,999")+({T("Size")}="20,000 or more"))),INDEX(SORT(_xlpm.t,3,-1),SEQUENCE(10),{{1,2,3}}))', big, [TXT, TXT, PCT])
w.write(35, 0, "Sector table built by one formula", H2); w.write(36, 0, "UNIQUE finds the sectors, COUNTIFS and AVERAGEIFS fill the columns, SORT ranks them by women's share of the top-paid quarter.", NOTE)
for j, h in enumerate(["Sector", "Employers", "Mean of median gaps", "Women in top-paid quarter"]): w.write(37, j, h, HEAD if j else HEADL)
w.set_row(37, 32)
g = x[x.year == "2021/22"].groupby("sector").agg(n=("year", "size"), m=("median_gap", "mean"), t=("w_top", "mean")).reset_index().sort_values("t", ascending=False)
spill(38, 0, f'=LET(_xlpm.s,UNIQUE(FILTER({T("Sector")},{T("Year")}=SelYear)),_xlpm.n,COUNTIFS({T("Year")},SelYear,{T("Sector")},_xlpm.s),_xlpm.m,AVERAGEIFS({T("Median gap")},{T("Year")},SelYear,{T("Sector")},_xlpm.s),_xlpm.t,AVERAGEIFS({T("Women top quarter")},{T("Year")},SelYear,{T("Sector")},_xlpm.s),SORT(CHOOSE({{1,2,3,4}},_xlpm.s,_xlpm.n,_xlpm.m,_xlpm.t),4,-1))', g.values.tolist(), [TXT, INT, PCT, PCT])
w.set_column(1, 1, 24)

# ---------------------------------------------------------------- README + Notes
w = S["README"]; w.set_column(0, 0, 26); w.set_column(1, 1, 108)
w.write(0, 0, "UK gender pay gap, 2017/18 to 2021/22", H1)
r = 2
for a, b in [("Question", "How big is the pay gap between men and women at UK employers, which sectors and sizes of employer have the widest gaps, and is it closing?"),
             ("Data", f"{N:,} reports from {d.employer_id.nunique():,} employers over five reporting years. Employers with 250 or more staff must publish these figures every year; some smaller ones choose to."),
             ("Source", "Gender Pay Gap Service, gender-pay-gap.service.gov.uk (Open Government Licence v3.0), as shared by TidyTuesday on 28 June 2022; retrieved December 2026."),
             ("What the gap means", "Median gap = how much lower the middle woman's hourly pay is than the middle man's, as a percentage of his. A minus figure means the middle woman earns more. It compares everyone at an employer, so it is not the same as unequal pay for the same job."),
             ("Made by", "Michael Gonella, Data Analytics Portfolio. Code, live dashboard and findings: github.com/mgonella-alt/uk-gender-pay-gap")]:
    w.write(r, 0, a, F(bold=True, valign="top")); w.write(r, 1, b, WRAP); r += 1
r += 1; w.write(r, 0, "Sheet", HEADL); w.write(r, 1, "What it does", HEADL); r += 1
for a, b in [("Dashboard", "Pick a year and a sector in the yellow cells. The headline figures and charts follow."), ("Analysis", "The calculations: by year, sector, employer size, and the selected sector against everyone."),
             ("Scenario", "What-if model: set a threshold and a cut in the yellow cells to see the effect on the average gap."), ("Employer lookup", "Type an employer's name to see its record and how it compares with its sector. Needs Excel 2021 or Microsoft 365."),
             ("Data", "The cleaned reports as an Excel table called tblPay, one row per employer and year."), ("Lookups", "Sector names, years, size bands and drop-down lists."), ("Notes", "Cleaning log and limits of the data.")]:
    w.write_url(r, 0, f"internal:'{a}'!A1", F(font_color=BLUE, underline=1, valign="top"), a); w.write(r, 1, b, WRAP); r += 1
r += 1; w.write(r, 0, "Colour key", HEADL); w.write(r, 1, "", HEADL); r += 1
w.write(r, 0, "2021/22", INPUT); w.write(r, 1, "Yellow cell, blue text: change this. Example entries are already filled in. Everything else is a formula or source data.", WRAP)
w = S["Notes"]; w.set_column(0, 0, 58); w.set_column(1, 1, 10); w.set_column(2, 2, 100)
w.write(0, 0, "Notes: cleaning and limits", H1)
for j, h in enumerate(["Cleaning step", "Rows", "Note"]): w.write(2, j, h, HEADL)
for i, (a, b, c) in enumerate(log):
    w.write(3 + i, 0, a, WRAP); w.write(3 + i, 1, b, F(num_format="#,##0", valign="top")); w.write(3 + i, 2, c, WRAP)
r = 5 + len(log); w.write(r, 0, "Limits", H2)
for i, t in enumerate(["Each employer counts once, whatever its size. These are typical employers, not the pay gap across all workers.",
                       "2019/20: enforcement was paused in March 2020 because of COVID-19, so about a third fewer employers reported. 2020/21 had a deadline six months later than usual.",
                       "Because who reports changes each year, the 'same employers, all five years' column is the fairest trend.",
                       "Employers list industry codes in number order, not by importance. The first code sets the sector, which may not be the main activity for those with several.",
                       "Pay-quarter shares are simple averages across employers.", "Names of the people who signed off each report, and postal addresses, were left out: the analysis does not need them."]):
    w.merge_range(r + 1 + i, 0, r + 1 + i, 2, t, WRAP)

for n in ("README", "Analysis", "Scenario", "Employer lookup", "Notes", "Lookups"):
    S[n].set_landscape(); S[n].fit_to_pages(1, 0); S[n].set_paper(9)
S["Dashboard"].activate()
S["README"].set_first_sheet()
wb.close()
print("Wrote", OUT, f"{OUT.stat().st_size/1e6:.1f} MB")
