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

## Reuse for another client

The same entry point supports separate client inputs and outputs; it does not overwrite the original report. The stock, RBI and SBI workbooks are bundled under `FADS-2026/source/market/` and are found automatically relative to the script, even when running from another folder. No file paths need to be edited in Python.

```bash
python FADS-2026/build_report.py --init-client "Client Name" --holder "FULL CLIENT NAME"
# Put E*TRADE XLSX files or lots.csv in FADS-2026/clients/client-name/broker/
python FADS-2026/build_report.py --client "Client Name"
# Or use an uploaded folder anywhere on the PC:
python FADS-2026/build_report.py --input-dir "path/to/client" --holder "FULL CLIENT NAME"
```

The default client output is `FADS-2026/clients/<client-slug>/output/FADS_2026_Form_1_Stock_Report_<client-slug>.xlsx`; use `--output` or `--output-dir` to override it. Prior workbooks and statements are optional and missing inputs are explicitly reported. Tickers, issuer groups and sale groups are discovered from broker data; additional tickers can be supplied in a client `market/US_Stock_History.xlsx` without replacing the bundled history. See [clients/README.md](clients/README.md) for folder layout, supported formats, the CSV/config templates and troubleshooting.

## Official references

- [CBDT Notification 114/2026 – Rules and Form 1](https://www.incometaxindia.gov.in/documents/d/guest/notification-no-114-2026-pdf)
- [CBDT Supplementary FAQs – Q55 (FX), Q73 (fractional shares), Q93 (earliest year)](https://www.incometaxindia.gov.in/documents/d/guest/supplementary-faqs-fast-ds-pdf)
- [RBI reference-rate archive](https://www.rbi.org.in/scripts/referenceratearchive.aspx)

This is a working paper, not an electronic filing or a tax opinion. It does not determine eligibility, category, tax/fee or legal cost-basis treatment.
