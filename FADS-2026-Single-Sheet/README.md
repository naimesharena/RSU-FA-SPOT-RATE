# FADS 2026 – simplified single-sheet stock report (standalone)

This folder is a self-contained package for the **simplified one-worksheet**
report for **DEEPAK KUMAR SINGH**. It contains only the generator code and
the input data actually required to build the report — nothing else.
Copy this whole folder anywhere and it runs on its own (Python + the two
packages in `code/requirements.txt`); it does not depend on any other
folder in this repository.

## Contents — only the required files

- **Code:** `code/build_report.py` (the generator), `code/requirements.txt`
- **GUI:** `run_app.py` (launcher, like the previous GUI) + `gui.py` (Tkinter window) — both in this folder
- **Broker lots (required):** `inputs/broker/`
  - `Amd_G&L_Expanded.xlsx`, `Qualcomm_G&L_Expanded.xlsx` — sale/lot transactions
  - `ByStatus_expanded_amd_holding.xlsx`, `ByStatus_expanded_qualcomm_holding.xlsx` — open holdings lots
- **Stock data (required):** `inputs/market/US_Stock_History.xlsx` — daily low/high/close per ticker
- **Exchange data (required):** `inputs/market/RBI_USD.xlsx` (RBI reference rates),
  `inputs/market/SBI_TT_BUY_USD.xlsx` (SBI TT BUY, historical columns)
- **Windows launcher:** `Run-GUI.bat` (open the `run_app.py` GUI window)
- **Output:** `output/FADS_2026_Single_Sheet_Report.xlsx`
- **Verification:** `tests/test_single_sheet.py`

The statement PDFs from the original evidence set are **not** included:
the generator never reads them. The prior-year workbook is also not
included — it was used only to fill column AE (historical acquisition
cost, reference only) and does not affect any Rule 3 value or total.
The seven files above are the complete calculation input set. (To get
AE filled, drop a prior workbook with a Stock Name/Purchase Date/Total
sheet into `inputs/previous/` and re-run.)

## The report

- **Worksheet:** `Form 1 Stocks` (the only worksheet), columns **A:AQ**, rows 1–37 for the bundled inputs.
- Form 1 columns are the original **A:AN**; the summary at the top uses the
  same **rows 1–13** (titles/KPIs, headers, 3 groups, `NEW-01`, TOTAL, closing note).
- Below the summary, the grouped years are expanded **transaction-wise**
  (rows 15–37): one row per lot with its own acquisition date and previous
  year. The post-cutoff AMD acquisition is shown with blank Form 1 amounts.
- Verify columns **AO:AQ**: AO = cost basis USD/share, AP = cost basis total
  USD, AQ = market/sale value USD. Live formulas: transaction `AQ = D×W`,
  `AP = D×AO`, `I = AP×Y`, **M (Rule 3(1)(c)(I)) = AQ×Y**, **O (FMV) = MAX(I,M)**;
  summary M = AQ×Y and summary I/O sum the transaction rows. X/Y are the
  RBI rate used per lot: the valuation-date rate for held lots, and the
  **sale-date RBI rate** (on/before the sale date) for lots sold before
  valuation — so a sold lot's I and M both convert at its sale-date rate.
- Bundled total: **₹15,592,152.14**.

## Run

**GUI window (recommended):** run the launcher in this folder —

```bash
python run_app.py
```

…or on Windows double-click **`Run-GUI.bat`**. The GUI has the same
layout as the previous FADS GUI — (1) holder and output file; (2)
stock/RBI/SBI market workbooks with Browse and Reset; (3)
ticker-to-stock-sheet mapping discovered from the selected files; (4)
transaction file tabs (G&L Sales, ByStatus Holdings, PDF Statements,
Prior workbook, Other/lots) — but only the single-sheet mode. There is
**no source-folder field**: the files listed in the tabs are the inputs.
The bundled broker workbooks are preloaded; use **Add/Remove** in the
tabs to change the selection, and the report is generated from exactly
the selected broker workbooks. Click **Generate new Excel working file**
at the bottom. Do not double-click
`code/build_report.py` expecting a window: it is the command-line
generator, so the terminal opens and closes at once. To generate from
the CLI in a terminal that stays open, open a terminal yourself and run
the command below. The GUI works with this folder alone.

From a terminal in this folder (command-line generation):

```bash
python -m pip install -r code/requirements.txt
python code/build_report.py
```

Default output: `output/FADS_2026_Single_Sheet_Report.xlsx`.

Useful options:

```bash
# Another holder / output name
python code/build_report.py --holder "FULL NAME" --output output/my-report.xlsx

# Use an existing input folder as-is (broker/previous/market layout, no moving files)
python code/build_report.py --input-dir path/to/inputs --holder "FULL NAME"

# Override only the stock/exchange workbooks with another folder
python code/build_report.py --market-dir path/to/market
```

The generator refuses to write output inside `code/` or `inputs/`.

## Making another report of the same type

Keep the same file names and sheet structures, and replace the data:

1. `inputs/broker/` — expanded G&L and ByStatus broker workbooks for the new client/tickers.
2. `inputs/market/US_Stock_History.xlsx` — stock history with Date/High/Low/Close columns per ticker sheet.
3. `inputs/market/RBI_USD.xlsx`, `inputs/market/SBI_TT_BUY_USD.xlsx` — updated exchange-rate histories.
4. `inputs/previous/` — optional prior-year workbook; only fills the AE reference column (leave empty/absent to keep AE blank — totals are unaffected).
5. Run `python code/build_report.py --holder "NEW CLIENT NAME"`.

Any ticker is supported (not just AMD/QCOM): the generator reads the
tickers from your selected broker workbooks and prices each one from the
sheet named after that ticker in the stock workbook (Section 2 in the
GUI — Browse to a stock workbook containing your tickers, e.g. an ADBE
sheet, if the bundled one doesn't have it). AMD/QCOM keep their known
issuer names; other tickers use the broker row's issuer/exchange/country
when present, otherwise the ticker as issuer with a US listing.

## Verify

```bash
python -m unittest discover -s tests -p 'test_*.py' -v
```

The tests build a temporary workbook and check the single worksheet
(`A1:AQ37`), summary values, transaction-wise expansion, AO:AQ Rule 3
formulas, and that `inputs/` contains exactly the 7 required files.
