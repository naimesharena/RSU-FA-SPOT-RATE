# Client inputs and outputs

The original report remains the default: running `python FADS-2026/build_report.py` without client options still creates `FADS-2026/FADS_2026_Form_1_Stock_Report.xlsx` for the original supplied data.

## Recommended folder layout

```text
FADS-2026/
  build_report.py
  source/market/                  # bundled; shared by every client
    US_Stock_History.xlsx
    RBI_USD.xlsx
    SBI_TT_BUY_USD.xlsx
  clients/
    <client-slug>/
      client.json                 # holder name and optional ticker metadata
      broker/                     # required: E*TRADE XLSX or lots.csv
      previous/                   # optional: prior FA workbook
      statements/                 # optional: E*TRADE PDFs or position CSV/XLSX
      market/                     # optional: stock/FX overrides, if needed
      output/                     # generated client report
```

From the repository root (or use the absolute script path from any working directory):

```bash
python FADS-2026/build_report.py --init-client "Client Name" --holder "FULL CLIENT NAME"
# Put broker files in FADS-2026/clients/client-name/broker/
python FADS-2026/build_report.py --client "Client Name"
```

The output is `FADS-2026/clients/client-name/output/FADS_2026_Form_1_Stock_Report_client-name.xlsx`. `--client` and folder names are slugged (lowercase, spaces become hyphens). No machine-specific paths are stored in Python. The market workbooks are found relative to the script, not the current working directory.

If files were uploaded elsewhere, select that folder explicitly; no code edit is needed:

```bash
python FADS-2026/build_report.py --input-dir "C:\Users\YourName\Documents\Client A" --holder "FULL CLIENT NAME"
# Optional output override:
python FADS-2026/build_report.py --input-dir "C:\Users\YourName\Documents\Client A" --holder "FULL CLIENT NAME" --output "C:\Users\YourName\Documents\Client A\output\Client_A.xlsx"
```

Use `--output-dir FOLDER` to choose a folder and keep the automatic client-specific filename. With `--input-dir`, the default output is `<input-dir>/output/FADS_2026_Form_1_Stock_Report_<folder-slug>.xlsx`. The generator never overwrites the original report or source files. Client folders, outputs and `client.json` are ignored by Git to avoid accidentally publishing personal data; the templates and shared market workbooks are tracked.

## Required broker input

Use either:

- E*TRADE `Sellable` and/or `G&L_Expanded` worksheets in `.xlsx`/`.xlsm` files. Files may have any name; the generator discovers sheets and ticker symbols from headers. It reads `Grant`/`Purchase` holdings and `Sell` transactions, preserves separate grants, and ignores unvested/summary rows.
- A standard `lots.csv` (or an Excel worksheet with the same headers). Copy `clients/lots.example.csv` to the client’s `broker/` folder and add rows; the template contains headers only. Minimum columns: `ticker,acquisition_date,quantity,cost_basis_usd`. For a sale, add `sale_date,sale_proceeds_usd`. `issuer,exchange,country,plan,grant` are optional and help populate Form 1 metadata. A generic Excel worksheet can have any sheet name; the header row must be within the first 20 rows.

Quantities must be positive (fractional shares are supported). Dates may be Excel dates or `YYYY-MM-DD`, `DD-MMM-YYYY`, `MM/DD/YYYY` or `DD/MM/YYYY`. USD basis and proceeds must be numeric; `$` and commas are accepted. In-scope lots without cost basis, or pre-valuation sales without proceeds, produce an actionable error instead of an invented value. If a holding and sale have the same nonempty grant, ticker, acquisition date and quantity, the sale record is retained once and a warning is shown.

## Optional inputs

- `previous/`: prior FA workbook in the original `FA VALUATION` layout or a CSV/XLSX with ticker, purchase date, shares, share price, INR rate and total columns. It is used only for comparison; it is never substituted for FADS valuation. Missing prior workbooks leave comparison columns blank and produce a warning.
- `statements/`: E*TRADE position PDFs (including combined statement periods) or a CSV/XLSX with `ticker,date,quantity` and optional `price_usd`. PDFs may also be placed in `broker/` or at the input root. Missing/unrecognized statements are marked **NOT PROVIDED** in Reconciliation; they are never treated as a match. Statements are not a substitute for broker lot data.

## Holder and issuer metadata

Set `holder` in `client.json` or pass `--holder`. The generator does not infer a holder from a filename. Copy `clients/client.example.json` for optional ticker overrides. Broker `issuer`, `exchange` and `country` fields are used when supplied; known bundled tickers have default issuer/exchange information. For other tickers, provide issuer/exchange/country in `client.json` or the broker file; missing values are flagged for review rather than guessed.

## Bundled stock and FX mapping

The following files are already included in the GitHub project and are read automatically from `FADS-2026/source/market/`:

| File | Use | Bundled ticker/series |
| --- | --- | --- |
| `US_Stock_History.xlsx` | Nasdaq daily stock history; average of low/high | `AAPL`, `ADBE`, `AMD`, `AMZN`, `AVGO`, `GOOGL`, `INTC`, `META`, `MSFT`, `MU`, `NVDA`, `QCOM`, `SNDK`, `SNPS`, `SOXX` |
| `RBI_USD.xlsx` | FADS USD/INR reference; last publication on or before valuation | `USD` worksheet |
| `SBI_TT_BUY_USD.xlsx` | Historical acquisition/sale reference only; latest positive card per date | `USD` worksheet |

No network or root ZIP is required for a new client when these bundled files are present. The fixed valuation date is **31 March 2026**. The bundled RBI series has no 31 March publication; the official supplementary FAQ Q55 specifies **30 March 2026, ₹94.6543 per USD**. SBI TT BUY is not substituted for RBI.

For a ticker absent from the bundle, put a custom `US_Stock_History.xlsx` in the client’s `market/` folder (or pass `--market-dir FOLDER`). It can contain only additional tickers: the bundled file is still searched for other tickers and missing dates. Each ticker may be a worksheet named exactly like the symbol with `Date,High,Low` (optional `Close/Last,Open,Volume`), or a flat worksheet with `Ticker,Date,High,Low`. Per-client/override rows take precedence on duplicate ticker/date; duplicates inside one file are rejected. `RBI_USD.xlsx` and `SBI_TT_BUY_USD.xlsx` can also be overridden individually in the same folder; absent files fall back to the bundle. The selected stock date, actual RBI date and historical SBI dates are visible in the workbook.

## Troubleshooting

- `No broker data found`: put a supported broker workbook or `lots.csv` in `broker/` (or at the input root).
- `Holder name is required`: add `holder` to `client.json` or pass `--holder`.
- `No stock history for TICKER`: add a worksheet/flat rows in client `market/US_Stock_History.xlsx`, or pass `--market-dir`.
- `No ... stock quote on or before`: add a quote covering the valuation date (or an earlier trading date); the generator never fabricates a quote.
- `Missing required RBI/SBI file`: restore the bundled workbook in `FADS-2026/source/market/` or provide the same filename in client `market/` / `--market-dir`.
