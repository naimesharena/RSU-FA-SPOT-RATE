# FADS 2026 – Form 1 stock report

Open **`FADS_2026_Form_1_Stock_Report.xlsx`**. The first tab, **Form 1 Stocks**, contains the requested fields and the highest-of formula. **Lot Working** contains the underlying lot calculations and the separate stock-price, exchange-rate, acquisition and sale dates. The copied original evidence is under `source/`.

## What is included

- AMD and QCOM holdings, the AMD sale before the valuation date, and a separate excluded AMD acquisition after the valuation date.
- The requested fields, including stock/issuer, quantity, type, exchange, country, holder, acquisition cost, acquisition dates, previous year, residential status, valuation date, Rule 3 value, and `MAX((v),(vii),(ix))`.
- Stock-price date and exchange-rate date columns; exact low/high/closing stock quotes and the actual RBI/SBI rate dates. The original prior workbook is copied unchanged for comparison.
- The supplied broker workbooks, E*TRADE PDFs, Nasdaq stock history, RBI USD reference history and SBI USD TT BUY history are copied into `source/`.

## Key calculation choices

- **Valuation date:** 31 March 2026. The prior workbook’s 31 December 2025 snapshot and peak-price calculation are not used for FADS.
- **Quoted shares:** average of the low and high on the valuation date (or the preceding trading date when no trading). AMD: `(196.41 + 204.00) / 2 = 200.205`; QCOM: `(125.78 + 129.29) / 2 = 127.535`. Closing prices are shown only as a reference.
- **USD/INR:** the official supplementary FAQ Q55 specifies the last RBI reference published before 31 March 2026: **₹94.6543 on 30 March 2026**. The 31 March SBI TT BUY rate and historical acquisition rates are not used for FADS conversion.
- **Cost basis:** default = broker-reported cost basis (G&L adjusted basis for sold lots, ByStatus estimated basis for open lots). The editable USD/share override and cash price, acquisition FMV, ordinary income and prior-workbook cost/FX are visible separately. Confirm the applicable Indian cost treatment, especially for ESPP.
- **Grouping:** current holdings are grouped by issuer; the AMD pre-valuation sale is separate under Rule 3(2). The grouped FMV sums per-lot higher-of values; an aggregate higher-of alternative is shown separately. The final asset column still uses `MAX(v,vii,ix)` as requested.
- **Sale / cutoff:** AMD 41 shares sold on 13 August 2025 are included separately under Rule 3(2). QCOM 75 shares sold on 13 May 2026 were still held at 31 March 2026. AMD 16 shares acquired on 8 May 2026 are excluded from valuation but shown for audit.
- **Residential status:** not present in the supplied sources; blank for confirmation. The report does not infer it from a postal address.
- **Reinvestment:** AMD sale proceeds were wired out on 14 August 2025, but their use/destination is unknown. No Rule 3(3) reduction is assumed; an optional input is available in Lot Working.

## Regenerate locally

Python 3.10+ is recommended. From the repository root:

```bash
python -m pip install -r FADS-2026/requirements.txt
python FADS-2026/build_report.py
python -m unittest discover -s FADS-2026/tests
```

The generator reads `source/` first and can recover missing originals from the supplied root ZIP archives. No network is needed to regenerate once the source files are present. The workbook includes cached formula results and is configured to recalculate in Excel.

## GUI (Tkinter desktop and optional browser)

From the repository root, install the requirements above and launch the desktop GUI:

```bash
python run_app.py
# Equivalent:
python FADS-2026/run_app.py
python FADS-2026/build_report.py --gui
```

On Windows, `py run_app.py` also works. Tkinter is normally included with Windows/macOS Python; on Debian/Ubuntu, install `python3-tk` if Python reports that Tkinter is missing. If Tkinter or a graphical display is unavailable, the launcher automatically falls back to the browser GUI and prints its URL. No extra Python package is required for the browser interface:

```bash
python run_app.py --web
# Headless / remote preview: bind explicitly and do not open a local browser
python run_app.py --web --host 0.0.0.0 --port 8000 --no-browser
# Simplified single-sheet report (same GUI, preselected mode):
python run_app.py --single
python run_app.py --single --web
python FADS-2026-Single-Sheet/code/build_report.py --gui
```

The interface follows the original GUI: a pinned **Generate new Excel working file** action, ticker-to-stock-sheet mapping, and separate **G&L Sales**, **ByStatus Holdings**, **PDF Statements** and **Prior workbook** tabs (plus **Other / lots**). Existing broker, prior and market files are preloaded; no renaming or folder restructuring is required. The default **Original supplied report** mode reproduces the original holder and calculation into `FADS_2026_Form_1_Stock_Report_original.xlsx`, leaving the committed original workbook untouched. Select **Single-sheet simplified** to generate the one-worksheet report (`Form 1 Stocks` summary plus transaction-wise details and AO:AQ Rule 3 verify formulas) through the same GUI/service; it reads the expanded broker workbooks in the selected source folder, supports individual stock/RBI/SBI overrides, and ignores the GUI file selections/mappings. Select **Another client / selected inputs** to enter a holder and add/remove files, browse a source folder or override stock/RBI/SBI workbooks. Matching ticker sheets are selected automatically; custom worksheet names can be mapped manually. The output field can be changed before generation; the browser also provides a download link. The desktop GUI can save anywhere; the browser saves inside `FADS-2026/` and accepts local uploads.

## Use the same folders for another client

**No folder or filename changes are required.** Keep the existing layout and place the client’s E*TRADE workbooks and PDFs in the same folders used by the original report:

```text
FADS-2026/source/broker/    G&L_Expanded, ByStatus/Sellable, and statement PDFs
FADS-2026/source/previous/  optional prior FA workbook
FADS-2026/source/market/    bundled stock, RBI and SBI workbooks
```

The generator discovers G&L and holdings worksheets by their headers, not by ticker-specific filenames. It uses the same workbook sheets and Form 1 fields as the original report. To build from these folders for another holder:

```bash
python FADS-2026/build_report.py --holder "FULL CLIENT NAME"
# Equivalent explicit form:
python FADS-2026/build_report.py --source --holder "FULL CLIENT NAME"
```

The output stays beside the original workbook as `FADS-2026/FADS_2026_Form_1_Stock_Report_<holder-slug>.xlsx`; the original report is not overwritten. Use `--output "path/to/report.xlsx"` to choose another filename, or `--client "Client Name"` to name the output separately. Running without client options still builds the original report exactly as before.

Separate client folders are optional, not required. `--input-dir "path/to/client"` remains available for uploads elsewhere, and `--init-client` can scaffold a separate folder if desired. Prior workbooks and statements are optional and missing inputs are explicitly reported. Additional tickers can be supplied in `source/market/US_Stock_History.xlsx` without changing code paths. See [clients/README.md](clients/README.md) for supported headers, templates and troubleshooting.

## Official references

- [CBDT Notification 114/2026 – Rules and Form 1](https://www.incometaxindia.gov.in/documents/d/guest/notification-no-114-2026-pdf)
- [CBDT Supplementary FAQs – Q55 (FX), Q73 (fractional shares), Q93 (earliest year)](https://www.incometaxindia.gov.in/documents/d/guest/supplementary-faqs-fast-ds-pdf)
- [RBI reference-rate archive](https://www.rbi.org.in/scripts/referenceratearchive.aspx)

This is a working paper, not an electronic filing or a tax opinion. It does not determine eligibility, category, tax/fee or legal cost-basis treatment.
