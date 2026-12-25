"""Clean the employer reports: one row per employer and reporting year, with sector, size band and public/private flag.
Also writes data/cleaning_log.csv, which lists every rule and how many rows it touched."""
from pathlib import Path
import pandas as pd

D = Path(__file__).resolve().parent.parent / "data"
RAW = D / "paygap_reports_2017_2022.csv.gz"

# SIC 2007 sections: first division, last division, section letter, official name (shortened), chart label
SIC = [
    (1, 3, "A", "Agriculture, forestry and fishing", "Agriculture"), (5, 9, "B", "Mining and quarrying", "Mining & quarrying"),
    (10, 33, "C", "Manufacturing", "Manufacturing"), (35, 35, "D", "Electricity, gas, steam and air conditioning supply", "Energy supply"),
    (36, 39, "E", "Water supply, sewerage and waste management", "Water & waste"), (41, 43, "F", "Construction", "Construction"),
    (45, 47, "G", "Wholesale and retail trade; repair of motor vehicles", "Wholesale & retail"),
    (49, 53, "H", "Transportation and storage", "Transport & storage"), (55, 56, "I", "Accommodation and food service activities", "Hotels & food service"),
    (58, 63, "J", "Information and communication", "IT & communications"), (64, 66, "K", "Financial and insurance activities", "Finance & insurance"),
    (68, 68, "L", "Real estate activities", "Real estate"), (69, 75, "M", "Professional, scientific and technical activities", "Professional & scientific"),
    (77, 82, "N", "Administrative and support service activities", "Admin & support services"),
    (84, 84, "O", "Public administration and defence", "Public administration"), (85, 85, "P", "Education", "Education"),
    (86, 88, "Q", "Human health and social work activities", "Health & social work"), (90, 93, "R", "Arts, entertainment and recreation", "Arts & recreation"),
    (94, 96, "S", "Other service activities", "Other services"), (97, 98, "T", "Activities of households as employers", "Households"),
    (99, 99, "U", "Activities of extraterritorial organisations", "Extraterritorial bodies"),
]
SECTOR = {l: s for _, _, l, _, s in SIC} | {"Z": "Not classified"}
OFFICIAL = {l: o for _, _, l, o, _ in SIC} | {"Z": "No SIC code supplied (mostly public bodies)"}
SMALL = ["T", "U"]  # under 30 employers a year: in every total, left out of sector rankings
SIZES = ["Less than 250", "250 to 499", "500 to 999", "1,000 to 4,999", "5,000 to 19,999", "20,000 or more", "Not provided"]
SIZEMAP = {"1000 to 4999": "1,000 to 4,999", "5000 to 19,999": "5,000 to 19,999", "Not Provided": "Not provided"}
YEARS = ["2017/18", "2018/19", "2019/20", "2020/21", "2021/22"]
QCOLS = ["w_lower", "w_lower_mid", "w_upper_mid", "w_top"]


def section(code):
    div = int(code) // 1000
    return next((l for a, b, l, _, _ in SIC if a <= div <= b), None)


def clean(write_log=False):
    d = pd.read_csv(RAW, dtype={"sic_codes": str, "company_number": str, "post_code": str})
    log = [("Rows in the source file", len(d), "TidyTuesday copy of the Gender Pay Gap Service download")]
    due = pd.to_datetime(d.due_date)
    y = due.dt.year - 1
    d["year"] = y.astype(str) + "/" + ((y + 1) % 100).astype(str).str.zfill(2)

    part = ~d.year.isin(YEARS)
    log.append(("Removed: reports for 2022/23", int(part.sum()), "Early filers only; the year was not finished when the data was downloaded"))
    d = d[~part]
    d = d.sort_values(["employer_id", "year", "date_submitted"])
    dup = d.duplicated(["employer_id", "year"], keep="last")
    log.append(("Removed: second report for the same employer and year", int(dup.sum()), "Latest submission kept"))
    d = d[~dup]
    bad = d.diff_median_hourly_percent > 100
    log.append(("Removed: impossible median gap (above 100%)", int(bad.sum()), "; ".join(f"{r.employer_name} {r.year}: {r.diff_median_hourly_percent}%" for r in d[bad].itertuples())))
    d = d[~bad].copy()
    badm = d.diff_mean_hourly_percent > 100
    log.append(("Blanked: impossible mean gap (above 100%)", int(badm.sum()), "; ".join(f"{r.employer_name} {r.year}: {r.diff_mean_hourly_percent}%" for r in d[badm].itertuples()) + "; the row's other figures are kept"))
    d.loc[badm, "diff_mean_hourly_percent"] = None

    codes = d.sic_codes.fillna("").str.split(":").map(lambda x: [c for c in x if c])
    secs = codes.map(lambda x: [section(c) for c in x if c != "1"])
    assert not secs.map(lambda x: None in x).any()
    d["section"] = secs.map(lambda x: x[0] if x else "Z")
    d["sector"] = d.section.map(SECTOR)
    log.append(("Labelled 'Not classified': no industry (SIC) code", int((d.section == "Z").sum()), "Kept in every total"))
    log.append(("Employers with SIC codes in more than one sector", int(secs.map(lambda x: len(set(x)) > 1).sum()), "Codes are listed in number order, not by importance; the first one sets the sector"))
    # Public bodies report to 31 March (others 5 April) or carry the service's own code 1. In 2020/21 everyone had one
    # October deadline, which hides the split, so an employer that is public in any year is treated as public in all.
    pub = codes.map(lambda x: "1" in x) | d.due_date.str.contains("-03-3")
    ever = pub.groupby(d.employer_id).transform("max")
    log.append(("Public body flag filled from the employer's other years", int((ever & ~pub).sum()), "Mostly 2020/21, when the shared October deadline hid the public/private split"))
    d["type"] = ever.map({True: "Public body", False: "Private or voluntary"})
    d["size"] = d.employer_size.replace(SIZEMAP)
    log.append(("Rows with no pay-quarter figures", int(d.female_top_quartile.isna().sum()), "Blank; left out of pay-quarter averages only"))
    log.append(("Kept: median gap below -100%", int((d.diff_median_hourly_percent < -100).sum()), "Possible in principle, though some look like errors; medians are barely affected"))
    d["all5"] = (d.groupby("employer_id").year.transform("nunique") == len(YEARS)).map({True: "Yes", False: "No"})
    d["late"] = d.submitted_after_the_deadline.map({True: "Yes", False: "No"})
    d = d.rename(columns={"employer_name": "employer", "diff_mean_hourly_percent": "mean_gap", "diff_median_hourly_percent": "median_gap",
                          "female_lower_quartile": "w_lower", "female_lower_middle_quartile": "w_lower_mid",
                          "female_upper_middle_quartile": "w_upper_mid", "female_top_quartile": "w_top"})
    d["employer"] = d.employer.str.replace(r"\s+", " ", regex=True).str.strip()
    d = d[["employer_id", "employer", "year", "section", "sector", "type", "size", "mean_gap", "median_gap"] + QCOLS + ["late", "all5"]]
    d = d.sort_values(["year", "employer", "employer_id"]).reset_index(drop=True)
    log.append(("Rows in the cleaned table", len(d), f"{d.employer_id.nunique():,} employers, {len(YEARS)} reporting years"))
    if write_log:
        pd.DataFrame(log, columns=["step", "rows", "note"]).to_csv(D / "cleaning_log.csv", index=False)
    return d, log


if __name__ == "__main__":
    d, log = clean(write_log=True)
    for s in log:
        print(f"{s[1]:>7,}  {s[0]}  ({s[2]})")
