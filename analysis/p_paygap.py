"""Dashboard spec: UK gender pay gap, 2017/18 to 2021/22."""
import sys
from pathlib import Path
import numpy as np, pandas as pd
sys.path.insert(0, str(Path(__file__).parent))
from helpers import ch, S, table, n, pct
from clean import clean, YEARS, SIZES, SECTOR, SMALL

Q = ["w_lower", "w_lower_mid", "w_upper_mid", "w_top"]
QL = ["Lowest-paid quarter", "Lower-middle", "Upper-middle", "Top-paid quarter"]
SZ = SIZES[:-1]
BINS = [-1000, -20, -10, -0.0001, 0.0001, 10, 20, 30, 40, 1000]
BL = ["Women 20%+ ahead", "Women 10–20%", "Women under 10%", "No gap", "Men under 10%", "Men 10–20%", "Men 20–30%", "Men 30–40%", "Men 40%+ ahead"]


def dist(s):
    a = [(s <= -20).sum(), ((s > -20) & (s <= -10)).sum(), ((s > -10) & (s < 0)).sum(), (s == 0).sum(), ((s > 0) & (s < 10)).sum(),
         ((s >= 10) & (s < 20)).sum(), ((s >= 20) & (s < 30)).sum(), ((s >= 30) & (s < 40)).sum(), (s >= 40).sum()]
    assert sum(a) == len(s)
    return [x / len(s) * 100 for x in a]


def paygap():
    d, _ = clean()
    L = YEARS[-1]; F0 = YEARS[0]; now = d[d.year == L]
    ranked = [SECTOR[k] for k in SECTOR if k not in SMALL]
    med = lambda g: g.median_gap.median()
    ym = d.groupby("year").median_gap.median()
    ty = d.pivot_table(index="year", columns="type", values="median_gap", aggfunc="median")
    f5 = d[d.all5 == "Yes"]; f5m = f5.groupby("year").median_gap.median()
    p5 = f5.pivot(index="employer_id", columns="year", values="median_gap")
    narrowed, widened = (p5[L] < p5[F0]).mean() * 100, (p5[L] > p5[F0]).mean() * 100
    sec = now[now.sector.isin(ranked)].groupby("sector").agg(n=("year", "size"), gap=("median_gap", "median"), top=("w_top", "mean"), low=("w_lower", "mean"),
                                                            men=("median_gap", lambda x: (x > 0).mean() * 100), wide=("median_gap", lambda x: (x >= 20).mean() * 100))
    sec0 = d[(d.year == F0)].groupby("sector").median_gap.median()
    sec["chg"] = sec.gap - sec0
    sec = sec.sort_values("gap", ascending=False)
    size = now.groupby("size").median_gap.median().reindex(SZ)
    qa = now[Q].mean()
    men, zero, women = (now.median_gap > 0).mean() * 100, (now.median_gap == 0).mean() * 100, (now.median_gap < 0).mean() * 100
    # medians that end in exactly 5 (0.25, 8.35) round up, as they do in Excel
    ym, f5m, ty, size, sec["gap"] = ym + 1e-9, f5m + 1e-9, ty + 1e-9, size + 1e-9, sec.gap + 1e-9
    names = [s for s in sec.index]
    warm = [1 if v >= 20 else 0 for v in sec.gap]
    top_sorted = sec.top.sort_values(ascending=False)

    views = {"All sectors": {
        "kpis": [["Typical (median) pay gap, 2021/22", pct(ym[L]), f"{ym[F0]:.1f}% in 2017/18"],
                 ["Employers where men are paid more", pct(men), f"women more: {women:.1f}%; no gap: {zero:.1f}%"],
                 ["Women in the top-paid quarter", pct(qa.w_top), f"{qa.w_lower:.1f}% of the lowest-paid quarter"],
                 ["Public bodies' typical gap", pct(ty.loc[L, "Public body"]), f"private or voluntary: {ty.loc[L, 'Private or voluntary']:.1f}%"]],
        "charts": [
            ch("line", "Pay gap by year", "Median of employers' median hourly pay gaps. 2019/20 is thinner: reporting was not enforced that year", YEARS,
               [S("All employers", ym.values, slot=0), S("Public bodies", ty["Public body"].values, slot=1), S("Private or voluntary", ty["Private or voluntary"].values, slot=2),
                S(f"The {n(len(p5))} that reported every year", f5m.reindex(YEARS).values, slot=6)], fmt="pct", span=2, yMin=0),
            ch("hbar", "Pay gap by sector", "Median employer's hourly pay gap, 2021/22; orange = 20% or more", names, [S("Median gap", sec.gap.values, colors=warm)], fmt="pct", tall=True),
            ch("hbar", "Women's share of the top-paid quarter", "Average across employers in each sector, 2021/22", list(top_sorted.index), [S("Women in top quarter", top_sorted.values, slot=0)], fmt="pct", tall=True),
            ch("bar", "Who is in each pay quarter", "Average share of women, 2021/22, from lowest-paid to top-paid", QL, [S("Women", qa.values, slot=1), S("Men", 100 - qa.values, color="muted")], fmt="pct", stacked=True, yMax=100),
            ch("bar", "Pay gap by employer size", "Median employer's hourly pay gap, 2021/22, by number of staff", SZ, [S("Median gap", size.values, slot=0)], fmt="pct"),
            ch("bar", "How wide are the gaps?", "Share of employers by size of median gap, 2021/22", BL, [S("Employers", dist(now.median_gap), colors=[2, 2, 2, "muted", 0, 0, 0, 0, 0])], fmt="pct", span=2),
            table("Sector table", "2021/22 reports; change is in percentage points since 2017/18",
                  ["Sector", "Employers", "Median gap %", "Change, points", "Men paid more %", "Gap of 20%+ (% of employers)", "Women in top quarter %", "Women in lowest quarter %"],
                  [[i, int(r.n), r.gap, f"{r.chg:+.1f}", r.men, r.wide, r.top, r.low] for i, r in sec.iterrows()],
                  colfmt=["text", "int", "dec1", "raw", "dec1", "dec1", "dec1", "dec1"], span=2),
        ]}}
    for s in sorted(ranked):
        g, gl = d[d.sector == s], now[now.sector == s]
        r = sec.loc[s]; gy = g.groupby("year").median_gap.median().reindex(YEARS)
        cnt = gl.groupby("size").size().reindex(SZ).fillna(0); sz = gl.groupby("size").median_gap.median().reindex(SZ); keep = [k for k in SZ if cnt[k] >= 10]
        rank = list(sec.index).index(s) + 1
        views[s] = {
            "kpis": [["Typical (median) pay gap, 2021/22", pct(r.gap), f"{gy[F0]:.1f}% in 2017/18; all employers {ym[L]:.1f}%"],
                     ["Rank among 20 sectors", f"{rank}", "1 = widest gap"],
                     ["Women in the top-paid quarter", pct(r.top), f"{r.low:.1f}% of the lowest-paid quarter"],
                     ["Employers reporting, 2021/22", n(r.n), f"men paid more at {r.men:.0f}% of them"]],
            "charts": [
                ch("line", f"Pay gap by year: {s}", "Median of employers' median hourly pay gaps", YEARS, [S(s, gy.values, slot=1), S("All employers", ym.values, color="muted")], fmt="pct", zero=True),
                ch("bar", "Women in each pay quarter", "Average share of women, 2021/22", QL, [S(s, gl[Q].mean().values, slot=1), S("All employers", qa.values, color="muted")], fmt="pct"),
                ch("bar", "How wide are the gaps?", "Share of employers by size of median gap, 2021/22", BL, [S(s, dist(gl.median_gap), slot=1), S("All employers", dist(now.median_gap), color="muted")], fmt="pct", span=2),
                ch("hbar", "Where it sits among sectors", f"Median gap, 2021/22; {s} highlighted", names, [S("Median gap", sec.gap.values, colors=[1 if k == s else "muted" for k in names])], fmt="pct", tall=True),
                ch("bar", "Pay gap by employer size", "Median gap, 2021/22; size bands with at least 10 employers", keep, [S(s, sz[keep].values, slot=1), S("All employers", size[keep].values, color="muted")], fmt="pct", tall=True),
            ]}

    edu = now[now.sector == "Education"]; em = edu.groupby("type").median_gap.agg(["size", "median"])
    pub_other = now[(now.type == 'Public body') & (now.sector != 'Education')].median_gap.median() + 1e-9
    hs = sec.loc["Health & social work"]
    wide = sec[sec.gap >= 20]
    drop = now.w_lower - now.w_top
    r_drop, r_top = drop.corr(now.median_gap), now.w_top.corr(now.median_gap)
    lat = {y: int((d.year == y).sum()) for y in YEARS}
    insights = [
        f"The typical gap has barely moved: {ym[F0]:.1f}% in 2017/18 and {ym[L]:.1f}% in 2021/22. Among the {n(len(p5))} employers that reported every year it did narrow, from {f5m[F0]:.1f}% to {f5m[L]:.1f}%, but {widened:.0f}% of them have a wider gap than when they started.",
        f"Sector matters most. In {len(wide)} sectors, employers have a typical gap of 20% or more: {', '.join(f'{k} ({v:.1f}%)' for k, v in wide.gap.items())}. Hotels & food service is at {sec.gap['Hotels & food service']:.1f}% and health & social work at {hs.gap:.1f}%.",
        f"Women hold {qa.w_top:.1f}% of top-paid jobs against {qa.w_lower:.1f}% of the lowest-paid. What goes with a wide gap is that drop from bottom to top (correlation {r_drop:.2f} across employers), not the share of women at the top on its own ({r_top:.2f}).",
        f"Public bodies report a wider typical gap ({ty.loc[L, 'Public body']:.1f}%) than private and voluntary employers ({ty.loc[L, 'Private or voluntary']:.1f}%). Schools explain much of it: {n(em.loc['Public body', 'size'])} public education bodies have a typical gap of {em.loc['Public body', 'median']:.1f}%, and the other public bodies {pub_other:.1f}%.",
        f"Men are paid more at {men:.0f}% of employers and women at {women:.0f}%; {zero:.0f}% report no gap. Size matters less than sector: from {size['250 to 499']:.1f}% at 250 to 499 staff to {size['20,000 or more']:.1f}% at 20,000 or more.",
    ]
    method = [
        f"{n(len(d))} reports from {n(d.employer_id.nunique())} employers. Removed: 125 early 2022/23 reports, 4 duplicates and 1 impossible gap (above 100%). Every step is in data/cleaning_log.csv.",
        "Each employer counts once, whatever its size, so these are typical employers, not the gap across all workers. The gap compares everyone at an employer; it does not measure unequal pay for the same job.",
        f"Who reports changes: enforcement was paused for 2019/20, when {n(lat['2019/20'])} employers reported against {n(lat['2018/19'])} the year before. The line for employers that reported in all five years is the fairest trend.",
        "Sector is the first industry code an employer lists; codes are in number order, so it may not be the main activity. Two sectors with under 30 employers are left out of rankings.",
    ]
    return {
        "slug": "uk-gender-pay-gap", "title": "UK Gender Pay Gap 2017–2022", "subtitle": "How big is it, where is it widest, and is it closing?",
        "eyebrow": "Public data · HR analytics · Excel",
        "lede": f"Employers with 250 or more staff must publish their gender pay gap every year. This project takes {n(len(d))} of those reports, builds a formula-driven Excel workbook on them, and compares sectors, employer sizes and five years of change.",
        "source": "Gender Pay Gap Service (OGL v3.0), via TidyTuesday",
        "source_full": "Gender Pay Gap Service, gender-pay-gap.service.gov.uk (Open Government Licence v3.0), via TidyTuesday 28 June 2022; retrieved December 2026",
        "footnote": "Data: gender-pay-gap.service.gov.uk, Open Government Licence v3.0; TidyTuesday 28 June 2022, retrieved December 2026",
        "filterLabel": "Sector", "views": views, "insights": insights, "method": method,
        "deck": {"headline": f"The typical pay gap is {ym[L]:.1f}%, much as it was in 2017/18"},
        "deckmap": [("Pay gap by year", 0), ("Pay gap by sector", 1), ("Who is in each pay quarter", 2), ("Pay gap by employer size", 4)],
    }
