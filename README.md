# House build cost explorer

An interactive page showing what the house cost: all-in and build-only totals,
cost per m², the VAT431NB refund, and breakdowns by trade, build stage, labour
vs materials and supplier, with spend over time. Invoices can be moved between
categories, split across several, or excluded; changes are kept in the
viewer's browser.

**No financial data is in this repository.** `data/` and `dist/` are gitignored.

## Build

1. Download from OneDrive `Y - Babcary House/Z - Invoices/`:
   - `0 - HMRC Claim/VAT431NB_Claim_Schedule_v9.xlsx` (output of the `vat-self-build` pipeline)
   - `1 - Spreadsheets/VAT - Costs APR25.xlsx` (the running cost tracker)
2. Run:

```bash
pip install openpyxl
python build_data.py --schedule VAT431NB_Claim_Schedule_v9.xlsx --tracker "VAT - Costs APR25.xlsx"
python build_page.py
```

`dist/index.html` is the finished, self-contained page.

- `build_data.py`: merges the sources, adds invoices read straight from the
  `X - NON VAT` folder (`EXTRA`) and assigns categories with keyword `RULES`.
  Add new invoices to `EXTRA`; fix a recurring miscategorisation in `RULES`.
- `app/index.html`: the page template; `build_page.py` bakes the data in.
