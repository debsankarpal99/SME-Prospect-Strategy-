# SME Prospect Strategy

Prospect list of Kolkata companies with loans of ₹5 Cr – ₹50 Cr, grouped by pincode.

## Data

| File | What it is |
|---|---|
| `data/raw/Pincode_Company.ods` | Original workbook: one sheet per pincode or pincode range |
| `data/processed/companies_clean.xlsx` | Cleaned, merged list: sheets **Companies**, **Pincode Summary**, **Duplicates Review** |
| `data/processed/companies_clean.csv` | Same Companies table as CSV |
| `scripts/clean_companies.py` | Script that builds the processed files from the raw workbook |

### Columns (Companies)

- `company_name`: cleaned name (upper case, spacing fixed, suffixes standardised: PVT LTD → PRIVATE LIMITED, LTD → LIMITED, LIMITED LIABILITY PARTNERSHIP → LLP, typos such as LIMTIED fixed)
- `data_source`: **Acumen** for every company in this list. Drop-down in Excel: Acumen / Unverified (use Unverified for companies added from other sources)
- `entity_type`: Private Limited / Public Limited / LLP / Other
- `pincode_from`, `pincode_to`: full 6-digit pincodes. Short sheet names were expanded (`21-29` → 700021–700029)
- `pincode_group`: readable pincode or range
- `exact_pincode`: TRUE when the sheet held a single pincode; FALSE when the company is only known to be somewhere in the range
- `also_listed_in`: other pincode groups where the same company was also listed. Duplicates are merged into one row, kept at the exact pincode where there is one, otherwise at the first sheet it appears in. **Duplicates Review** shows which row was kept
- `original_name`, `source_sheet`: as in the raw file, for traceability

### Rebuild

```bash
soffice --headless --convert-to xlsx --outdir /tmp data/raw/Pincode_Company.ods
python3 scripts/clean_companies.py /tmp/Pincode_Company.xlsx
```
