# UK Gender Pay Gap 2017–2022

*Public data · HR analytics · Excel*

**How big is the gender pay gap at UK employers, where is it widest, and is it closing?** Employers with 250 or more staff must publish their figures every year. This project takes 48,581 of those reports, from 12,738 employers over five years, and puts them in an Excel workbook that runs on live formulas.

**[Download the Excel workbook](excel/uk-gender-pay-gap.xlsx)** · **[Open the interactive dashboard](https://mgonella-alt.github.io/uk-gender-pay-gap/)** · [Findings deck (PDF)](deck/uk-gender-pay-gap-findings.pdf) · [PowerPoint](deck/uk-gender-pay-gap-findings.pptx)

![Excel dashboard](images/excel_dashboard.png)

*The Excel dashboard. Pick a year and a sector in the yellow cells and the headline figures and charts follow.*

## My approach

I wanted a project where Excel does the real work, so the workbook calculates its results from the cleaned reports with live formulas. 327 of its figures were checked against a separate Python calculation. What I’d point to first is the trend: the headline gap looks flat, but it did narrow at the employers that reported every year.

*Built with AI assistance (Claude). Figures checked against the source data.*

## At a glance

| Typical (median) pay gap, 2021/22 | Employers where men are paid more | Women in the top-paid quarter | Public bodies' typical gap |
|---|---|---|---|
| **9.7%** | **78.0%** | **40.5%** | **15.3%** |
| 9.4% in 2017/18 | women more: 13.5%; no gap: 8.5% | 54.7% of the lowest-paid quarter | private or voluntary: 8.4% |

A gap of 9.7% means the middle woman earns about 90p an hour for every £1 the middle man earns at the typical employer.

## Key findings

- The typical gap has barely moved: 9.4% in 2017/18 and 9.7% in 2021/22. Among the 5,579 employers that reported every year it did narrow, from 11.2% to 10.0%, but 41% of them have a wider gap than when they started.
- Sector matters most. In 4 sectors, employers have a typical gap of 20% or more: Construction (24.3%), Finance & insurance (23.0%), Education (21.6%), Mining & quarrying (20.5%). Hotels & food service is at 0.3% and health & social work at 1.9%.
- Women hold 40.5% of top-paid jobs against 54.7% of the lowest-paid. What goes with a wide gap is that drop from bottom to top (correlation 0.60 across employers), not the share of women at the top on its own (-0.10).
- Public bodies report a wider typical gap (15.3%) than private and voluntary employers (8.4%). Schools explain much of it: 867 public education bodies have a typical gap of 26.1%, and the other public bodies 9.6%.
- Men are paid more at 78% of employers and women at 13%; 9% report no gap. Size matters less than sector: from 10.5% at 250 to 499 staff to 7.2% at 20,000 or more.

## What this means for an HR or policy team

- **A minority of employers carry much of the gap.** 2,932 of the 10,425 employers (28%) that reported in 2021/22 have a median gap of 20% or more. If they halved it, the average employer gap would fall from **12.2% to 7.7%**, over a third of it. This assumes every other employer stays as it is. The sum is in [`analysis/scenario.py`](analysis/scenario.py) and on the workbook's Scenario sheet, where you can change the threshold and the cut.
- **Education is the largest group to start with.** It has 664 of those 2,932 employers (23%). Women are 79% of its lowest-paid quarter and 63% of its top-paid quarter.
- **Compare like with like.** Which employers report changes from year to year, so the trend for the 5,579 that reported every year is a better guide than the headline figure.

## The Excel workbook

| Sheet | What it does | Techniques |
|---|---|---|
| Dashboard | Year and sector pickers, four headline figures, five native charts | Data validation lists, defined names, `INDEX`/`MATCH`, conditional formatting |
| Analysis | Every figure behind the dashboard: by year, sector, size and pay quarter | `COUNTIFS`, `AVERAGEIFS`, `MEDIAN(IF())` array formulas (Excel has no MEDIANIFS), `SMALL` with a tie-break to rank sectors, colour scales, data bars |
| Scenario | What if the widest gaps were cut? | Input cells with validation, `SUMIFS`, structured references |
| Employer lookup | Type an employer's name to see its record against its sector | `XLOOKUP`, `LET`, `FILTER`, `SORT`, `UNIQUE`, `SEQUENCE` (Excel 2021 or Microsoft 365) |
| Pivot | Average gap by sector and year | PivotTable with Year and Sector slicers |
| Data | 48,581 cleaned reports, one row per employer and year | Excel Table (`tblPay`) |
| Lookups, Notes | Sector names and lists; cleaning log and limits | |

![PivotTable with slicers](images/excel_pivot.png)

*The Pivot sheet in Excel. It shows averages, so its figures differ from the medians on the Dashboard: a PivotTable has no median option.*

The analysis sheets hold formulas, not pasted results. [`analysis/check_workbook.py`](analysis/check_workbook.py) compares 327 of the calculated figures with a separate pandas calculation, and they all match.

## Data & method

- 48,581 reports from 12,738 employers. Removed: 125 early 2022/23 reports, 4 duplicates and 1 impossible gap (above 100%). Every step is in data/cleaning_log.csv.
- Each employer counts once, whatever its size, so these are typical employers, not the gap across all workers. The gap compares everyone at an employer; it does not measure unequal pay for the same job.
- Who reports changes: enforcement was paused for 2019/20, when 6,923 employers reported against 10,471 the year before. The line for employers that reported in all five years is the fairest trend.
- Sector is the first industry code an employer lists; codes are in number order, so it may not be the main activity. Two sectors with under 30 employers are left out of rankings.
- Public bodies are those reporting to the 31 March deadline or carrying the service's own public-sector code. In 2020/21 every employer had the same October deadline, so the label is carried over from an employer's other years.
- The names of the people who signed each report, and employers' postal addresses, are left out of this repository because the analysis doesn't use them.

**Source:** Gender Pay Gap Service, gender-pay-gap.service.gov.uk (Open Government Licence v3.0), via TidyTuesday 28 June 2022; retrieved December 2026. Contains public sector information licensed under the [Open Government Licence v3.0](https://www.nationalarchives.gov.uk/doc/open-government-licence/version/3/).

## Interactive dashboard

![Interactive dashboard](images/dashboard.png)

- KPI cards, 6 charts, a sector table and a **sector filter** that changes every chart
- Hover tooltips, a table view for every chart, light and dark mode

## Repository contents

```
excel/                     the Excel workbook
index.html                 interactive dashboard (self-contained, Chart.js)
data/                      employer reports (compressed CSV) and the cleaning log
analysis/                  Python: cleaning, workbook build, checks, scenario, dashboard build
deck/                      findings deck (.pptx and .pdf)
images/                    screenshots and link preview
```

## Reproduce

```bash
pip install -r analysis/requirements.txt
python analysis/clean.py            # cleaning steps and data/cleaning_log.csv
python analysis/build_workbook.py   # rebuilds the workbook as excel/uk-gender-pay-gap-rebuilt.xlsx
python analysis/check_workbook.py   # checks the published workbook against pandas
python analysis/build.py            # rebuilds index.html
```

The published workbook is the rebuilt file plus the Pivot sheet, which was added in Excel.

## Tools

Excel (formulas, tables, PivotTable and slicers, native charts) · Python (pandas, XlsxWriter, openpyxl) · Chart.js · PowerPoint · GitHub Pages

---
Michael Gonella · Data Analytics Portfolio
