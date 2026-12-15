"""Merge the per-pincode sheets of data/raw/Pincode_Company.ods into one clean table.

Each sheet name is a Kolkata pincode or range. Short forms such as "13-15" mean
700013-700015 (every pincode starts with 7000..). Companies in a range sheet are
tagged with the full range, since the sheet does not say which exact pincode.

Companies from that workbook are tagged data_source = "Acumen"; their contact
columns stay blank, to be filled in later. Companies from
data/raw/West_Bengal_B2B_File.xlsx are added as "Unverified", with all their
columns kept. The Excel output has a drop-down on data_source
(Acumen / Unverified).

Usage: python3 scripts/clean_companies.py [acumen.xlsx|.ods] [b2b.xlsx]
(.ods needs odfpy; or convert first: soffice --headless --convert-to xlsx file.ods)
"""
import html
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
OUT_DIR = ROOT / "data" / "processed"
LOOKUP_FILE = ROOT / "data" / "enrichment" / "web_lookup.csv"
LOOKUP_COLS = ["cin", "registered_address", "registered_pincode", "incorporation_date", "company_status",
               "lookup_source", "lookup_checked_on", "lookup_notes"]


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
    s = re.sub(r"\s+", " ", s).rstrip(" .,?")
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


def read_workbook(path: str) -> dict[str, pd.DataFrame]:
    """Read every sheet; .ods files are converted with LibreOffice when odfpy is missing."""
    if path.endswith(".ods"):
        try:
            import odf  # noqa: F401
        except ImportError:
            import subprocess
            import tempfile
            out = tempfile.mkdtemp()
            subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", out, path],
                           check=True, capture_output=True)
            path = str(Path(out) / (Path(path).stem + ".xlsx"))
    return pd.read_excel(path, sheet_name=None, header=None, dtype=str)


def build_acumen(path: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    sheets = read_workbook(path)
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
    print(f"Acumen: excluded {excluded.sum()} non-company entries")
    all_rows = all_rows[~excluded]

    dups = all_rows[all_rows.duplicated("company_name", keep=False)].sort_values(["company_name", "pincode_from"])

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
    dups.insert(0, "data_source", "Acumen")
    dups["reason"] = "Same company name in more than one pincode sheet"
    clean = clean.sort_values(["pincode_from", "company_name"]).reset_index(drop=True)
    clean["data_source"] = "Acumen"
    print(f"Acumen: {len(all_rows)} rows -> {len(clean)} companies")
    return clean, dups


def tidy(v):
    if not isinstance(v, str):
        return v
    v = html.unescape(v).replace("\\n", " ")  # HTML codes such as &rsquo;, literal "\n" text
    v = re.sub(r"\s+", " ", v).strip()
    return v or None


def clean_phones(v, mobile: bool):
    """Normalise each number: digits only, India code / trunk 0 dropped for mobiles. Joined with ', '."""
    if not isinstance(v, str):
        return None
    out = []
    for part in re.split(r"[/,;]", v):
        digits = re.sub(r"\D", "", part)
        if not digits:
            continue
        # Several "91XXXXXXXXXX" numbers run together with no separator.
        if mobile and len(digits) > 12 and len(digits) % 12 == 0 and all(
                digits[i:i + 2] == "91" for i in range(0, len(digits), 12)):
            chunks = [digits[i:i + 12] for i in range(0, len(digits), 12)]
        else:
            chunks = [digits]
        for d in chunks:
            if mobile and len(d) == 12 and d.startswith("91"):
                d = d[2:]
            elif mobile and len(d) == 11 and d.startswith("0"):
                d = d[1:]
            if d not in out:
                out.append(d)
    return ", ".join(out) or None


def clean_emails(v):
    """Lower-case, split on commas/semicolons/slashes/spaces, drop fragments without an @."""
    if not isinstance(v, str):
        return None
    v = re.sub(r"\s+@\s*|@\s+", "@", v.lower())
    parts = [p.strip(" ?.") for p in re.split(r"[\s,;/]+", v)]
    out = []
    for p in parts:
        if "@" in p and p not in out:
            out.append(p)
    return ", ".join(out) or None


def clean_pin(pin, address):
    """6-digit pincode from the Pin column, else from the address; None if neither has one."""
    for text in (pin, address):
        if isinstance(text, str):
            m = re.search(r"(?<!\d)([1-9]\d{2})\s?(\d{3})(?!\d)", text)
            if m:
                return int(m.group(1) + m.group(2))
    return None


B2B_COLUMNS = {  # raw header -> output column
    "Person Name": "contact_person", "Add.": "address", "City": "city", "State": "state",
    "Landline": "landline", "Mobile": "mobile", "Email": "email", "Website": "website",
    "Business Details": "business_details",
}
CONTACT_COLS = list(B2B_COLUMNS.values())


def build_b2b(path: str, acumen: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    raw = pd.read_excel(path, dtype=str)
    raw.columns = raw.columns.str.strip()
    raw = raw.map(tidy)
    raw = raw[raw["Company Name"].notna()]

    b = pd.DataFrame({
        "company_name": raw["Company Name"].map(clean_name),
        "original_name": raw["Company Name"],
        **{new: raw[old] for old, new in B2B_COLUMNS.items()},
        "pin_raw": raw["Pin"],
        "source_sheet": Path(path).stem + " row " + raw["S.no"],
    })
    b["state"] = b["state"].str.title()
    b["landline"] = raw["Landline"].map(lambda v: clean_phones(v, mobile=False))
    b["mobile"] = raw["Mobile"].map(lambda v: clean_phones(v, mobile=True))
    b["email"] = b["email"].map(clean_emails)
    pins = [clean_pin(p, a) for p, a in zip(raw["Pin"], raw["Add."])]
    b["pincode_from"] = b["pincode_to"] = pd.array(pins, dtype="Int64")
    b["pincode_group"] = b["pincode_from"].astype("string")
    b["exact_pincode"] = b["pincode_from"].notna()
    b["entity_type"] = b["company_name"].map(entity_type)
    b["data_source"] = "Unverified"

    # Same company listed twice = same cleaned name and same first mobile number.
    # Keep the most complete row.
    b["_key_mobile"] = b["mobile"].fillna("").str.split(",").str[0]
    b["_filled"] = b.notna().sum(axis=1)
    key = ["company_name", "_key_mobile"]
    dup_mask = b.duplicated(key, keep=False)
    kept = b.sort_values("_filled", ascending=False, kind="stable").drop_duplicates(key)
    dups = b[dup_mask].copy()
    dups["kept"] = dups.index.isin(kept.index)
    dups = dups.sort_values(["company_name", "kept"], ascending=[True, False]).drop(columns=["_key_mobile", "_filled"])
    dups["reason"] = "Same company name and mobile number"
    b = kept.sort_index().drop(columns=["_key_mobile", "_filled"])

    # Flag rows whose name is also in the Acumen list (kept as separate rows for verification).
    acumen_ids = dict(zip(acumen["company_name"], acumen["id"]))
    b["matches_acumen_id"] = b["company_name"].map(acumen_ids).astype("Int64")
    print(f"B2B: {len(raw)} rows -> {len(b)} after removing {len(raw) - len(b)} duplicates; "
          f"{b['matches_acumen_id'].notna().sum()} names also in Acumen; "
          f"{b['pincode_from'].notna().sum()} with a pincode")
    return b, dups



MARKETPLACES = ("amazon.", "flipkart.", "myntra.", "indiamart.", "shopclues.", "justdial.", "tradeindia.",
                "exportersindia.", "facebook.", "snapdeal.", "meesho.", "sulekha.")
EMAIL_RE = re.compile(r"[\w.+-]+@[\w-]+(\.[\w-]+)+")
# West Bengal pincodes are 700000-743999 (postal circle 70-74).
WB_PIN = range(700000, 744000)


def check_row(r) -> tuple[str, str]:
    """Offline format checks. Returns (verification_status, verification_notes)."""
    if r["data_source"] == "Acumen" and pd.isna(r["mobile"]) and pd.isna(r["email"]):
        return "Pending – no contact details yet", ""
    notes = []
    if isinstance(r["mobile"], str):
        nums = r["mobile"].split(", ")
        bad = [n for n in nums if not re.fullmatch(r"[6-9]\d{9}", n)]
        if bad:
            kind = "landline number in mobile column" if all(n.startswith("33") for n in bad) else "invalid mobile"
            notes.append(f"{kind}: {', '.join(bad)}")
    else:
        notes.append("no mobile")
    if isinstance(r["email"], str):
        bad = [e for e in re.split(r"\s*[,;]\s*", r["email"]) if e and not EMAIL_RE.fullmatch(e)]
        if bad:
            notes.append(f"invalid email: {', '.join(bad)}")
    else:
        notes.append("no email")
    if isinstance(r["website"], str) and any(m in r["website"].lower() for m in MARKETPLACES):
        notes.append("website is a marketplace/listing link, not the company's own site")
    pin = r["pincode_from"]
    if pd.notna(pin):
        if int(pin) not in WB_PIN:
            notes.append(f"pincode {int(pin)} is outside West Bengal")
        elif r["city"] == "Kolkata" and not str(int(pin)).startswith(("700", "711", "743")):
            notes.append(f"pincode {int(pin)} does not match city Kolkata")
    else:
        notes.append("no pincode")
    serious = [n for n in notes if not n.startswith(("no ", "website"))]
    status = "Format issues – check" if serious else "Format OK – not yet verified online"
    return status, "; ".join(notes)

COLS = ["id", "company_name", "data_source", "entity_type", "pincode_from", "pincode_to", "pincode_group",
        "exact_pincode", *CONTACT_COLS, "matches_acumen_id", "also_listed_in", "original_name",
        "pin_raw", "source_sheet", *LOOKUP_COLS, "verification_status", "verification_notes"]


def apply_lookups(clean: pd.DataFrame) -> pd.DataFrame:
    """Merge web lookup results (one row per company id) and update the verification status."""
    if not LOOKUP_FILE.exists():
        return clean
    w = pd.read_csv(LOOKUP_FILE, dtype=str).rename(columns={
        "source_url": "lookup_source", "checked_on": "lookup_checked_on", "notes": "lookup_notes"})
    w["id"] = w["id"].astype(int)
    names = clean.set_index("id")["company_name"]
    wrong = w[w["company_name"] != w["id"].map(names)]
    if len(wrong):
        raise SystemExit(f"web_lookup.csv ids no longer match company names:\n{wrong[['id', 'company_name']]}")
    w = w.drop_duplicates("id", keep="last").set_index("id")
    clean = clean.set_index("id")
    for c in LOOKUP_COLS:
        clean[c] = w[c].reindex(clean.index)
    status = w["lookup_status"].reindex(clean.index)
    clean.loc[status == "Found", "verification_status"] = "Verified – web"
    clean.loc[status == "Partial", "verification_status"] = "Partly verified – web"
    clean.loc[status == "Not found", "verification_status"] = "Not found online"
    # Does the registered pincode fall in the pincode group we already had?
    reg = pd.to_numeric(clean["registered_pincode"], errors="coerce")
    outside = reg.notna() & clean["pincode_from"].notna() & ~reg.between(clean["pincode_from"], clean["pincode_to"])
    clean.loc[outside, "verification_notes"] = (clean.loc[outside, "verification_notes"].fillna("")
                                                + "; registered pincode is outside the listed pincode group").str.lstrip("; ")
    print(f"web lookups applied: {status.value_counts().to_dict()}; registered pincode outside group: {outside.sum()}")
    return clean.reset_index()


def autosize(ws) -> None:
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col in ws.iter_cols(max_row=min(ws.max_row, 2000)):
        width = max(len(str(c.value or "")) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(width + 2, 50)


def main(acumen_path: str, b2b_path: str) -> None:
    acumen, acumen_dups = build_acumen(acumen_path)
    acumen.insert(0, "id", range(1, len(acumen) + 1))
    b2b, b2b_dups = build_b2b(b2b_path, acumen)
    b2b = b2b.sort_values(["pincode_from", "company_name"], na_position="last")
    b2b.insert(0, "id", range(len(acumen) + 1, len(acumen) + len(b2b) + 1))

    clean = pd.concat([acumen, b2b], ignore_index=True).reindex(columns=COLS)
    checked = clean.apply(check_row, axis=1, result_type="expand")
    clean["verification_status"], clean["verification_notes"] = checked[0], checked[1]
    clean = apply_lookups(clean).reindex(columns=COLS)
    dups = pd.concat([acumen_dups, b2b_dups], ignore_index=True)
    dups = dups[[c for c in ["data_source", *COLS, "kept", "reason"] if c in dups.columns]]

    summary = (clean.assign(pincode_group=clean["pincode_group"].fillna("Not given"))
               .groupby(["data_source", "pincode_group"], sort=False)
               .size().reset_index(name="companies"))

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    clean.to_csv(OUT_DIR / "companies_clean.csv", index=False)
    with pd.ExcelWriter(OUT_DIR / "companies_clean.xlsx", engine="openpyxl") as xw:
        clean.to_excel(xw, sheet_name="Companies", index=False)
        summary.to_excel(xw, sheet_name="Pincode Summary", index=False)
        dups.to_excel(xw, sheet_name="Duplicates Review", index=False)
        # Drop-down on data_source, extended past the data so rows added later get it too.
        ws = xw.sheets["Companies"]
        col = ws.cell(row=1, column=COLS.index("data_source") + 1).column_letter
        dv = DataValidation(type="list", formula1='"Acumen,Unverified"', allow_blank=True,
                            showErrorMessage=True, errorTitle="Data source",
                            error="Choose Acumen or Unverified")
        ws.add_data_validation(dv)
        dv.add(f"{col}2:{col}{len(clean) + 20000}")
        for ws in xw.book.worksheets:
            autosize(ws)

    print(f"total: {len(clean)} rows")
    print(clean.groupby(["data_source", "entity_type"]).size().to_string())
    print(clean.groupby(["data_source", "verification_status"]).size().to_string())


if __name__ == "__main__":
    args = sys.argv[1:]
    main(args[0] if len(args) > 0 else str(ROOT / "data" / "raw" / "Pincode_Company.ods"),
         args[1] if len(args) > 1 else str(ROOT / "data" / "raw" / "West_Bengal_B2B_File.xlsx"))
