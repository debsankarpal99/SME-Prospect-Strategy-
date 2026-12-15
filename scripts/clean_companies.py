"""Merge the per-pincode sheets of data/raw/Pincode_Company.ods into one clean table.

Each sheet name is a Kolkata pincode or range. Short forms such as "13-15" mean
700013-700015 (every pincode starts with 7000..). Companies in a range sheet are
tagged with the full range, since the sheet does not say which exact pincode.

All companies in this workbook are tagged data_source = "Acumen". The Excel
file has a drop-down on that column (Acumen / Unverified) for companies added
later from other sources.

Usage: python3 scripts/clean_companies.py <input.xlsx or .ods>
(.ods needs odfpy; or convert first: soffice --headless --convert-to xlsx file.ods)
"""
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
OUT_DIR = ROOT / "data" / "processed"


def to_pin(part: str) -> int:
    part = part.strip()
    return int(part) if len(part) == 6 else 700000 + int(part)


def parse_sheet_name(name: str) -> tuple[int, int, str]:
    """Return (pincode_from, pincode_to, readable label) for a sheet name."""
    s = name.strip()
    if "&" in s:  # list of individual pincodes, e.g. "700005 & 700006"
        pins = [to_pin(p) for p in s.split("&")]
        return min(pins), max(pins), " & ".join(map(str, pins))
    m = re.fullmatch(r"(\d+)\s*(?:-|to)\s*(\d+)", s, flags=re.I)
    if m:
        a, b = to_pin(m.group(1)), to_pin(m.group(2))
        return a, b, f"{a}-{b}"
    p = to_pin(s)
    return p, p, str(p)


SUFFIXES = [  # (pattern, standard form), applied to the upper-cased name
    (r"\bLIMITED LIABILITY PARTNERSHIP$", "LLP"),
    (r"\bL\s?TD$|\bLT$|\bLD$|\bLIMITE$|\bLIMITEDS$|\bLIMTIED$", "LTD"),  # typos -> LTD, expanded below
    (r"\bPVT\.?\s*LTD\.?$", "PRIVATE LIMITED"),
    (r"\bPRIVATE\s+LTD\.?$", "PRIVATE LIMITED"),
    (r"\bPVT\.?\s+LIMITED$", "PRIVATE LIMITED"),
    (r"\bLTD\.?$", "LIMITED"),
]


def clean_name(raw: str) -> str:
    s = re.sub(r"\s+", " ", str(raw)).strip().upper()
    s = re.sub(r"\.(?=[A-Z])", ". ", s)  # "PVT.LTD." -> "PVT. LTD."
    s = re.sub(r"\s+", " ", s).rstrip(" .,")
    for pat, rep in SUFFIXES:
        s = re.sub(pat, rep, s)
    return s.strip()


# Entries that are not prospects (chambers, hospital, foundation); removed on request.
EXCLUDE = {
    "THE BENGAL CHAMBER OF COMMERCE AND INDUSTRY",
    "BHARAT CHAMBER OF COMMERCE",
    "PARK HOSPITALS",
    "THE GANGES MANUFACTURING COMPANY",
    "DESUN HEALTH CITY FOUNDATION",
}


def entity_type(name: str) -> str:
    if name.endswith("PRIVATE LIMITED"):
        return "Private Limited"
    if name.endswith("LLP"):
        return "LLP"
    if name.endswith("LIMITED"):
        return "Public Limited"
    return "Other"


def main(path: str) -> None:
    sheets = pd.read_excel(path, sheet_name=None, header=None, dtype=str)
    rows = []
    for sheet, df in sheets.items():
        pin_from, pin_to, label = parse_sheet_name(sheet)
        names = df.apply(lambda r: next((v for v in r if isinstance(v, str) and v.strip()), None), axis=1)
        for raw in names.dropna():
            rows.append({
                "company_name": clean_name(raw),
                "original_name": re.sub(r"\s+", " ", raw).strip(),
                "pincode_from": pin_from,
                "pincode_to": pin_to,
                "pincode_group": label,
                "exact_pincode": pin_from == pin_to,
                "source_sheet": sheet,
            })
    all_rows = pd.DataFrame(rows)
    all_rows["entity_type"] = all_rows["company_name"].map(entity_type)
    excluded = all_rows["company_name"].isin(EXCLUDE)
    print(f"excluded {excluded.sum()} non-company entries")
    all_rows = all_rows[~excluded]

    dup_mask = all_rows.duplicated("company_name", keep=False)
    dups = all_rows[dup_mask].sort_values(["company_name", "pincode_from"])

    clean = all_rows.drop_duplicates(["company_name", "pincode_group"]).copy()
    groups = clean.groupby("company_name")["pincode_group"].transform(lambda g: " | ".join(g))
    clean["also_listed_in"] = [
        " | ".join(x for x in g.split(" | ") if x != own) for g, own in zip(groups, clean["pincode_group"])
    ]
    # One row per company: keep an exact-pincode row over a range row, else the first sheet's row.
    # The other groups stay visible in `also_listed_in`.
    clean["_order"] = range(len(clean))
    clean = (clean.sort_values(["exact_pincode", "_order"], ascending=[False, True])
             .drop_duplicates("company_name").drop(columns="_order"))
    dups["kept"] = dups.index.isin(clean.index)
    clean = clean.sort_values(["pincode_from", "company_name"]).reset_index(drop=True)
    clean.insert(0, "id", range(1, len(clean) + 1))
    clean["data_source"] = "Acumen"
    cols = ["id", "company_name", "data_source", "entity_type", "pincode_from", "pincode_to", "pincode_group",
            "exact_pincode", "also_listed_in", "original_name", "source_sheet"]
    clean = clean[cols]

    summary = (clean.groupby(["pincode_group", "pincode_from", "pincode_to"], sort=False)
               .size().reset_index(name="companies"))

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    clean.to_csv(OUT_DIR / "companies_clean.csv", index=False)
    with pd.ExcelWriter(OUT_DIR / "companies_clean.xlsx", engine="openpyxl") as xw:
        clean.to_excel(xw, sheet_name="Companies", index=False)
        summary.to_excel(xw, sheet_name="Pincode Summary", index=False)
        dups.to_excel(xw, sheet_name="Duplicates Review", index=False)
        # Drop-down on data_source, extended past the data so rows added later get it too.
        ws = xw.sheets["Companies"]
        col = ws.cell(row=1, column=cols.index("data_source") + 1).column_letter
        dv = DataValidation(type="list", formula1='"Acumen,Unverified"', allow_blank=True,
                            showErrorMessage=True, errorTitle="Data source",
                            error="Choose Acumen or Unverified")
        ws.add_data_validation(dv)
        dv.add(f"{col}2:{col}{len(clean) + 20000}")
        for ws in xw.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for col in ws.columns:
                width = max(len(str(c.value or "")) for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(width + 2, 60)

    print(f"raw rows: {len(all_rows)}  clean rows: {len(clean)}  "
          f"unique companies: {clean['company_name'].nunique()}  "
          f"names in >1 row: {dups['company_name'].nunique()}")
    print(clean["entity_type"].value_counts().to_string())
    print(summary.to_string(index=False))


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else str(ROOT / "data" / "raw" / "Pincode_Company.ods"))
