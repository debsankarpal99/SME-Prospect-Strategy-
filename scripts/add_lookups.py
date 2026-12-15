"""Append lookup results to data/enrichment/web_lookup.csv.

Reads CSV rows on stdin with the columns
  id,lookup_status,cin,registered_address,registered_pincode,incorporation_date,company_status,source_url,notes
fills in company_name (from data/processed/companies_clean.csv) and today's date,
and replaces any earlier row for the same id.
"""
import sys
from datetime import date
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
LOOKUP = ROOT / "data" / "enrichment" / "web_lookup.csv"
COLS = ["id", "company_name", "lookup_status", "cin", "registered_address", "registered_pincode",
        "incorporation_date", "company_status", "source_url", "checked_on", "notes"]

new = pd.read_csv(sys.stdin, dtype=str)
bad = set(new["lookup_status"]) - {"Found", "Partial", "Not found"}
if bad:
    raise SystemExit(f"unknown lookup_status: {bad}")
names = pd.read_csv(ROOT / "data" / "processed" / "companies_clean.csv", dtype=str, usecols=["id", "company_name"])
new = new.merge(names, on="id", how="left")
if new["company_name"].isna().any():
    raise SystemExit(f"unknown ids: {new.loc[new['company_name'].isna(), 'id'].tolist()}")
new["checked_on"] = date.today().isoformat()
old = pd.read_csv(LOOKUP, dtype=str) if LOOKUP.exists() else pd.DataFrame(columns=COLS)
out = pd.concat([old[~old["id"].isin(new["id"])], new[COLS]], ignore_index=True)
out = out.sort_values("id", key=lambda s: s.astype(int))
out.to_csv(LOOKUP, index=False)
print(f"added {len(new)}: {new['lookup_status'].value_counts().to_dict()}; total looked up: {len(out)}")
