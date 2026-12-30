# Retail profitability (simulated) - Task 02: Analyze sales and margins
Synthetic practice data; not a real client.
## Tools
Python 3 (openpyxl for the workbook, pandas for the independent check), LibreOffice for formula recalculation. AI assistance (Claude) was used to write the scripts and draft the notes.
## Workflow (original to output)
1. retail-sales-raw.csv (525 rows, 8 fields) is kept unchanged and copied into Raw_Data.
2. Clean_Data flags each row as Valid or Excluded using formulas (date validity is checked by the script).
3. Analysis (month x region x category), Month_Category and Summary aggregate the valid rows with SUMIFS and COUNTIFS.
## Setup / reproduce
pip install openpyxl pandas
python build_workbook.py retail-sales-raw.csv retail_sales_analysis.xlsx
python run_tests.py   (needs LibreOffice, with soffice on the PATH)
python add_notes.py
## Decisions and assumptions
- Task 01 cleaned rows were not supplied, so cleaning rules were defined here.
- 25 exact duplicate rows removed (first copy kept).
- 10 rows with invalid-date excluded, 7 rows with missing unit_price excluded (not imputed). 483 valid rows remain.
- Category text trimmed and capitalised (for example "home " becomes "Home").
- returned=1 rows are excluded from net sales and cost but counted in the return rate.
- Gross margin = gross profit / net sales; N/A when net sales is zero.
- Month is taken from the order date. No currency is stated in the data dictionary.
## Limitations
- Excluding rows with bad dates or missing prices understates totals.
- validation-template.csv was not available, so a validation log with its own columns is used.
- Data covers 1 January to 30 May 2026 only; no year-on-year comparison is possible.
- Gross profit ignores overheads, shipping, discounts and tax.
- Findings describe what happened, not why. Findings text does not update if data changes.
- Editing dates in Raw_Data requires rerunning the script.
