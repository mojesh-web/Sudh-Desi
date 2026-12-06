# Sudh Desi — Product Catalogue Automation

A reusable Python workflow for updating an Excel product catalogue using a farmer delivery extract, with conservative fuzzy SKU matching and exception reporting.

## Features

- Overwrite sale price and MRP; add delivered quantity to existing stock.
- Normalize product names, aliases, spelling and word order; validate pack sizes and units.
- Flag ambiguous matches, missing or invalid data, and duplicate target SKUs for review.
- Preserve non-target catalogue cell values and produce a separate audit workbook.
- Run locally without an AI API or proprietary Python dependency.

## Setup and execution

Requires Python 3.10+ and openpyxl. Supply your authorized local input workbooks; the company-provided files and generated reports are intentionally excluded from this public repository.

```powershell
python -m pip install -r requirements.txt
python update_catalogue.py --products "Product Details XL.xls" --farmer "Farmer Extract XL.xls" --out output
python -m unittest -v test_matching
```

The input workbooks must contain the `Products` and `Product Orders` worksheets and the headers defined in `CAT_FIELDS` and `FARM_FIELDS` in the script. OOXML workbooks with an `.xls` extension are accepted; genuine legacy `.xls` workbooks must be saved as `.xlsx` first.

## Matching methodology

The engine normalizes Unicode, punctuation and aliases, compares sorted words and fuzzy similarity, checks distinguishing words, filters processed-product mismatches, and validates pack sizes. Automatic matches require a name score of at least 0.90 and a margin of 0.08 over competing compatible candidates; scores of at least 0.76 can enter review. Scores are heuristics rather than probabilities. Category supports matching but is not a hard filter. Only enabled, compatible SKUs are automatically updated.

## Outputs

- `output/Updated_Product.xlsx`: updated catalogue.
- `output/Matching_Report.xlsx`: summary, all deliveries, unmatched items, manual review and unit warnings.

## Assumptions and limitations

Stock uses literal Delivered Qnty, not Count of Pack. Review unit discrepancies before production import. Missing/invalid values, inconsistent prices and duplicate target SKUs are held for review. Reprocessing the same delivery against an already updated catalogue can double-add stock; use the original catalogue or a new delivery batch. The script preserves other cell values, but openpyxl may remove unsupported optional Excel extensions. Never commit confidential workbooks to a public repository.

## Tests

Nine unit tests cover word ordering, aliases, spelling, generic-word false positives, pack conversion, piece weight, invalid values and ambiguous or incompatible packs. The Windows-compatible implementation was tested in a Python environment on Linux; direct Windows execution has not been verified.

## Interactive Streamlit dashboard

Run locally from the repository root:

```powershell
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

Open the local URL displayed in the terminal (usually http://localhost:8501). Choose **Upload Excel files** or **Try sample data**, then click **Run catalogue update**. The dashboard provides KPI cards, outcome and similarity charts, before/after pricing and stock tables, exception filters, searchable audit records and downloads of both generated workbooks. Sample data is fictional. Actual uploads are processed using temporary local files, with outputs retained in the current Streamlit session. Use a trusted local instance for company data; no input or output workbooks are tracked by Git.

Ambiguous matches remain unchanged and must be resolved outside the dashboard. This is a local application, not a deployed public service. Dashboard browser execution has not yet been independently verified.
