# FADS 2026 – simplified single-sheet stock report

This folder is an isolated copy for **DEEPAK KUMAR SINGH**. The original workbook, `FADS-2026/FADS_2026_Form_1_Stock_Report.xlsx`, is not modified.

## Deliverable

- **Workbook:** `output/FADS_2026_Single_Sheet_Report.xlsx`
- **Worksheet:** `Form 1 Stocks` (the only worksheet)
- **Generator:** `code/build_report.py` (one Python file)
- **Dependencies:** `code/requirements.txt`
- **Copied inputs:** `inputs/broker/`, `inputs/market/`, `inputs/previous/`
- **Verification:** `tests/test_single_sheet.py`

The workbook uses the **same 40 columns** as the original `Form 1 Stocks` sheet. For the bundled DEEPAK inputs the Form 1 summary at the top uses the same **rows 1–13**: titles/KPIs, headers, 3 Form 1 groups, `NEW-01`, blank row, TOTAL and closing note.

Below that summary, on the same worksheet, the grouped years are expanded **transaction-wise** (rows 15–37, same 40 columns): one row per lot with its single acquisition date in J and that transaction’s own previous year in K/AK, plus quantity, cost, market/FMV/asset values, stock/RBI/SBI dates and sale details where applicable. The post-cutoff AMD acquisition is shown at the end with blank Form 1 amounts and an “excluded” note. No other sheets are included, and the full stock/RBI/SBI histories are not copied into the workbook.

Group totals are calculated by the generator from the broker, prior-workbook and market inputs. Derived columns that can be calculated within the sheet remain Excel formulas (for example `P = MAX(I,M,O)`, `W`, `AC`, `AD`, `AJ`, status and the TOTAL row). The bundled total is **₹15,645,272.00**.

The statement PDFs in `inputs/broker/` are retained as evidence copies. The simplified generator reads the expanded broker spreadsheets for lots, the prior workbook’s `FA VALUATION` sheet for the AE reference column, and the stock/RBI/SBI workbooks for the actual quote/FX dates shown on the Form 1 sheet. It supports AMD and QCOM, which are the tickers in the bundled inputs.

## Run

From the repository root:

```bash
python -m pip install -r FADS-2026-Single-Sheet/code/requirements.txt
python FADS-2026-Single-Sheet/code/build_report.py
```

Or from this folder:

```bash
python -m pip install -r code/requirements.txt
python code/build_report.py
```

The default output is `output/FADS_2026_Single_Sheet_Report.xlsx`. The existing-layout inputs can be used without moving files:

```bash
python FADS-2026-Single-Sheet/code/build_report.py --input-dir FADS-2026/source --holder "DEEPAK KUMAR SINGH" --output FADS-2026-Single-Sheet/output/existing-layout.xlsx
```

Use `--output` or `--output-dir` to choose a separate output location. `--market-dir` can override the bundled market files. The generator refuses to overwrite the original report or files/folders under `code/` and `inputs/`.

## Verify

```bash
python -m unittest discover -s FADS-2026-Single-Sheet/tests -p 'test_*.py' -v
```

The tests generate a temporary workbook, check that it has exactly one `Form 1 Stocks` worksheet at `A1:AN37`, compare the summary numeric/date values with the original Form 1 sheet, verify the transaction-wise year expansion and totals, and confirm that the 16 copied inputs are byte-identical to the original source copies.
