# SME Prospect Strategy

Prospect list of West Bengal companies. Two sources, merged into one table:

- **Acumen**: Kolkata companies with loans of ₹5 Cr – ₹50 Cr, grouped by pincode. Contact columns are blank, to be filled in later.
- **Unverified**: the West Bengal B2B directory, with contact details, still to be verified.

## Data

| File | What it is |
|---|---|
| `data/raw/Pincode_Company.ods` | Acumen list as received: one sheet per pincode or pincode range |
| `data/raw/West_Bengal_B2B_File.xlsx` | B2B directory as received |
| `data/processed/companies_clean.xlsx` | Cleaned, merged list: sheets **Companies**, **Pincode Summary**, **Duplicates Review** |
| `data/processed/companies_clean.csv` | Same Companies table as CSV |
| `data/enrichment/web_lookup.csv` | Results of online lookups, one row per company, with source link and date. Merged into the processed files on rebuild |
| `scripts/clean_companies.py` | Script that builds the processed files from both raw files |

### Columns (Companies)

- `company_name`: cleaned name (upper case, spacing fixed, suffixes standardised: PVT LTD → PRIVATE LIMITED, LTD → LIMITED, LIMITED LIABILITY PARTNERSHIP → LLP, typos such as LIMTIED fixed)
- `data_source`: **Acumen** for every company in this list. Drop-down in Excel: Acumen / Unverified (use Unverified for companies added from other sources)
- `entity_type`: Private Limited / Public Limited / LLP / Other
- `pincode_from`, `pincode_to`: full 6-digit pincodes. Acumen: short sheet names expanded (`21-29` → 700021–700029). B2B: from the Pin column (spaces removed), else found in the address; blank if neither has one
- `pincode_group`: readable pincode or range
- `exact_pincode`: TRUE when the sheet held a single pincode; FALSE when the company is only known to be somewhere in the range
- `contact_person`, `address`, `city`, `state`, `landline`, `mobile`, `email`, `website`, `business_details`: from the B2B file; blank for Acumen. Phone numbers are digits only, +91 dropped from mobiles, several numbers separated by commas
- `matches_acumen_id`: for a B2B row whose company name is also in the Acumen list, the `id` of that Acumen row
- `also_listed_in`: other pincode groups where the same company was also listed. Duplicates are merged into one row, kept at the exact pincode where there is one, otherwise at the first sheet it appears in. **Duplicates Review** shows which row was kept
- `original_name`, `pin_raw`, `source_sheet`: as in the raw files, for traceability (`source_sheet` gives the B2B file's S.no)

- `verification_status`: where each row stands in verification
  - `Pending – no contact details yet`: Acumen rows, to be filled
  - `Format OK – not yet verified online`: phone/email/pincode formats look right
  - `Format issues – check`: something looks wrong; see the notes
  - `Verified – web`: CIN and registered address found online (see `lookup_source`)
  - `Partly verified – web`: only some details found
  - `Not found online`: searched, nothing reliable found; fields left blank
- `cin`, `registered_address`, `registered_pincode`, `incorporation_date`, `company_status`, `lookup_source`, `lookup_checked_on`, `lookup_notes`: from `data/enrichment/web_lookup.csv`. Sources are company-data sites that republish MCA records (Zauba, Tofler, etc.), not MCA itself
- `verification_notes`: what the checks found (invalid mobile, landline in the mobile column, broken email, marketplace link instead of own website, pincode outside West Bengal or not matching the city, missing fields)

B2B rows with the same company name and the same mobile number were merged, keeping the most complete row; they are listed in **Duplicates Review**.

### Rebuild

```bash
python3 scripts/clean_companies.py            # reads data/raw/*, writes data/processed/*
python3 scripts/add_lookups.py < batch.csv    # record a batch of online lookups, then rebuild
```
