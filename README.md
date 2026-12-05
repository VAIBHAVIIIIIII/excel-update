# The Match Batch 🌱

A Python catalogue updater that matches supplier extracts to products, updates prices and stock, and flags uncertain matches for review. Built as a practical assignment.

The original input and output workbooks are deliberately excluded. Supply your own compatible spreadsheets. Python 3.10+; standard library only.

```bash
python update_catalogue.py PRODUCT.xlsx EXTRACT.xlsx --out output --config config.json
python -m unittest test_update
```

Names are normalized and ranked, while pack sizes, ambiguous candidates, invalid values, and duplicate targets are checked before updates. Outputs include an updated workbook and match, manual-review, and unmatched reports. The updater reads XLSX/OOXML files, including files incorrectly named .xls; it does not support legacy binary XLS.
