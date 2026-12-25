# FADS 2026 – simplified single-sheet stock report, purchase-date FX variant (standalone)

This folder is a self-contained package for the **simplified one-worksheet**
report — the same report as the sibling `FADS-2026-Single-Sheet/` folder,
with **one calculation difference** and **no prefilled details** (below).
It contains only the generator code and the input data actually required
to build the report — nothing else. Copy this whole folder anywhere and
it runs on its own (Python + the two packages in `code/requirements.txt`);
it does not depend on any other folder in this repository.

## What is different from the original folder

- **Cost of acquisition (In ₹) (column I) is converted at the RBI reference
  rate on each lot's original purchase date** — the latest RBI rate on or
  before that lot's acquisition date — instead of the valuation-date
  RBI rate. The purchase-date rate and its date are shown per lot in the
  verify columns **AR** (rate) and **AS** (date).
- Everything else is unchanged: **Rule 3(1)(c)(I) value (M)** still uses
  the valuation-date RBI rate for held lots (latest on/before 31-Mar-2026
  = 30-Mar-2026, ₹94.6543/USD) and the sale-date RBI rate for sold lots,
  `O (FMV) = MAX(I, M)` per lot, ByStatus lots use
  **Purchase Date FMV only**, G&L sold lots use Adjusted Cost Basis.
  Because cost is now lower for older lots, FMV (O/P) falls for lots whose
  cost previously exceeded their Rule 3 value.
- Bundled-input result: total cost **I12 = ₹10,559,422.27** (original
  folder: ₹11,941,805.18), M12 = ₹15,182,062.85, total FMV
  **P12 = ₹15,293,092.07** (original folder: ₹15,592,152.14). Lots sold
  before valuation convert their Rule 3 value at the **sale-date RBI
  rate** in both folders.
- **No prefilled details:** the holder name starts blank and is required
  (GUI field / CLI `--holder`); there is no hard-coded ticker→issuer or
  ticker→sheet mapping in the code. Tickers are discovered from the
  selected broker files and priced from the sheet named after the ticker
  in the provided stock workbook (the GUI mapping rows start blank =
  auto). Issuer names come from the broker rows when present, otherwise
  the ticker itself with a US listing.

## Contents — only the required files

- **Code:** `code/build_report.py` (the generator), `code/requirements.txt`
- **GUI:** `run_app.py` (launcher) + `gui.py` (Tkinter window) — both in this folder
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

- **Worksheet:** `Form 1 Stocks` (the only worksheet), columns **A:AS**, rows 1–37 for the bundled inputs.
- Form 1 columns are the original **A:AN**; the summary at the top uses the
  same **rows 1–13** (titles/KPIs, headers, 3 groups, `NEW-01`, TOTAL, closing note).
- Below the summary, the grouped years are expanded **transaction-wise**
  (rows 15–37): one row per lot with its own acquisition date and previous
  year, ordered held lots first, then sold lots, then excluded lots
  (by ticker and date within each). The post-cutoff acquisition is shown
  with blank Form 1 amounts.
- Verify columns **AO:AS**: AO = cost basis USD/share, AP = cost basis total
  USD, AQ = market/sale value USD, **AR = RBI rate on/before the lot's
  purchase date**, **AS = that RBI rate's date**. Live formulas:
  transaction `AQ = D×W`, `AP = D×AO`, **`I = AP×AR`** (purchase-date RBI),
  **M (Rule 3(1)(c)(I)) = AQ×Y** (valuation-date RBI for held lots;
  sale-date RBI for lots sold before valuation), **O (FMV) = MAX(I,M)**;
  summary M = AQ×Y, summary I/O sum the transaction rows, summary AR is
  the weighted-average purchase-date rate implied by I/AP and summary AS
  is the earliest purchase-date RBI date in the group.
- Bundled total: **₹15,293,092.07**. If a lot's purchase date is before
  the first RBI rate in `RBI_USD.xlsx`, its Cost (I) stays blank and a
  warning is printed.

## Run

**GUI window (recommended):** run the launcher in this folder —

```bash
python run_app.py
```

…or on Windows double-click **`Run-GUI.bat`**. Enter the holder name
(no name is prefilled). The GUI has the same layout as the previous
FADS GUI — (1) holder and output file; (2) stock/RBI/SBI market
workbooks with Browse and Reset; (3) ticker-to-stock-sheet mapping
discovered from the selected files (blank = sheet named after the
ticker); (4) transaction file tabs (G&L Sales, ByStatus Holdings, PDF
Statements, Prior workbook, Other/lots) — but only the single-sheet
purchase-date-FX mode. There is **no source-folder field**: the files
listed in the tabs are the inputs. The bundled broker workbooks are
preloaded; use **Add/Remove** in the tabs to change the selection, and
the report is generated from exactly the selected broker workbooks.
Click **Generate new Excel working file** at the bottom. Do not
double-click `code/build_report.py` expecting a window: it is the
command-line generator, so the terminal opens and closes at once. To
generate from the CLI in a terminal that stays open, open a terminal
yourself and run the command below. The GUI works with this folder alone.

From a terminal in this folder (command-line generation; `--holder` is
required — no name is prefilled):

```bash
python -m pip install -r code/requirements.txt
python code/build_report.py --holder "FULL NAME"
```

Default output: `output/FADS_2026_Single_Sheet_Report_<holder-slug>.xlsx`.

Useful options:

```bash
# Explicit output path
python code/build_report.py --holder "FULL NAME" --output output/my-report.xlsx

# Use an existing input folder as-is (broker/previous/market layout, no moving files)
python code/build_report.py --input-dir path/to/inputs --holder "FULL NAME"

# Override only the stock/exchange workbooks with another folder
python code/build_report.py --market-dir path/to/market --holder "FULL NAME"
```

The generator refuses to write output inside `code/` or `inputs/`.

## Making another report of the same type

Keep the same file names and sheet structures, and replace the data:

1. `inputs/broker/` — expanded G&L and ByStatus broker workbooks for the new client/tickers.
2. `inputs/market/US_Stock_History.xlsx` — stock history with Date/High/Low/Close columns per ticker sheet.
3. `inputs/market/RBI_USD.xlsx`, `inputs/market/SBI_TT_BUY_USD.xlsx` — updated exchange-rate histories (the RBI history must reach back before the earliest purchase date used for Cost).
4. `inputs/previous/` — optional prior-year workbook; only fills the AE reference column (leave empty/absent to keep AE blank — totals are unaffected).
5. Run `python code/build_report.py --holder "NEW CLIENT NAME"`.

Any ticker is supported (not just AMD/QCOM): the generator reads the
tickers from your selected broker workbooks and prices each one from the
sheet named after that ticker in the stock workbook (Section 2 in the
GUI — Browse to a stock workbook containing your tickers, e.g. an ADBE
sheet, if the bundled one doesn't have it). Fractional share quantities
are supported.

## Verify

```bash
python -m unittest discover -s tests -p 'test_*.py' -v
```

The tests build a temporary workbook and check the single worksheet
(`A1:AS37`), summary values (including purchase-date Cost I and the
AR/AS verify columns), transaction-wise expansion, AO:AS formulas, and
that `inputs/` contains exactly the 7 required files.
