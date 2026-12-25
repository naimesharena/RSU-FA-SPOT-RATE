# FADS 2026 – simplified single-sheet stock report

This folder is an isolated copy for **DEEPAK KUMAR SINGH**. The original workbook, `FADS-2026/FADS_2026_Form_1_Stock_Report.xlsx`, is not modified. The simplified report is now also wired into the previous FADS GUI as its **Single-sheet simplified** mode, so there is one GUI/code path for the original, single-sheet and another-client reports; this standalone generator remains available without the GUI.

## Deliverable

- **Workbook:** `output/FADS_2026_Single_Sheet_Report.xlsx`
- **Worksheet:** `Form 1 Stocks` (the only worksheet)
- **Generator:** `code/build_report.py` (one Python file)
- **Dependencies:** `code/requirements.txt`
- **Copied inputs:** `inputs/broker/`, `inputs/market/`, `inputs/previous/`
- **Verification:** `tests/test_single_sheet.py`

The Form 1 columns are the original **A:AN (40 columns)**. For the bundled DEEPAK inputs the Form 1 summary at the top uses the same **rows 1–13**: titles/KPIs, headers, 3 Form 1 groups, `NEW-01`, blank row, TOTAL and closing note.

Below that summary, on the same worksheet, the grouped years are expanded **transaction-wise** (rows 15–37): one row per lot with its single acquisition date in J and that transaction’s own previous year in K/AK, plus quantity, cost, market/FMV/asset values, stock/RBI/SBI dates and sale details where applicable. The post-cutoff AMD acquisition is shown at the end with blank Form 1 amounts and an “excluded” note. No other sheets are included, and the full stock/RBI/SBI histories are not copied into the workbook.

Three verify columns (**AO:AQ**) are added on the right so Rule 3 can be checked in Excel: AO = cost basis USD/share, AP = cost basis total USD, AQ = market/sale value USD. The formulas are: transaction AQ = D×W, AP = D×AO, I = AP×Y, **M (Rule 3(1)(c)(I)) = AQ×Y**, **O (FMV) = MAX(I,M)** per transaction; summary M = summary AQ×Y and summary I/O sum the transaction rows for that group.

Group totals are calculated by the generator from the broker, prior-workbook and market inputs, and the verify columns above show the workings in the sheet. Derived columns remain Excel formulas (for example `P = MAX(I,M,O)`, `W`, `AC`, `AD`, `AJ`, status and the TOTAL row). The bundled total is **₹15,645,272.00**.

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

## Use the previous GUI (recommended)

From the repository root, the existing launcher opens the same desktop/browser GUI preselected to the simplified mode:

```bash
python FADS-2026/run_app.py --single
python FADS-2026/run_app.py --single --web
```

Equivalently, this standalone code delegates to that GUI:

```bash
python code/build_report.py --gui
python code/build_report.py --web
```

In **Single-sheet simplified** mode, choose the source folder if needed and optionally override the stock/RBI/SBI workbooks individually, then click **Generate new Excel working file**. It reads the expanded broker workbooks in that source folder; GUI file-tab selections and ticker-sheet mappings are ignored in this mode (they remain available in Another-client mode). The GUI protects the original workbook and source folders in the same way as the CLI.

## Verify

```bash
python -m unittest discover -s FADS-2026-Single-Sheet/tests -p 'test_*.py' -v
```

The tests generate a temporary workbook, check that it has exactly one `Form 1 Stocks` worksheet at `A1:AQ37`, compare the summary numeric/date values with the original Form 1 sheet, verify the AO:AQ Rule 3 formulas and transaction-wise year expansion, and confirm that the 16 copied inputs are byte-identical to the original source copies.
