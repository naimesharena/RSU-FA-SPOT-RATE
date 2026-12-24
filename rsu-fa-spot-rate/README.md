# RSU FA Spot-Rate — Offline Build

A fully **offline** variant of the Foreign Assets & Income Tax Working Tool with one
calculation change: **all Schedule FA conversions now use the SPOT DATE** instead of the
previous prior-month-end fallback.

## What changed vs the original tool

| Area | Original | This build |
|---|---|---|
| **Schedule FA FX** (acquisition, sale, 31-Dec closing, peak-date) | Prior month-end (`rate_on_or_before(prior month last date)`) | **Spot date** — latest supplied rate **on/before the date itself** |
| **Capital Gains / Dividend / Other Income FX** | Prior month-end | Unchanged (prior month-end), per the “FA only” scope |
| **Exchange rates** | Fetched from GitHub on Generate | Read from the local `data/` folder — **no network** |
| **Stock prices** | Stooq/Yahoo APIs, or GitHub feed | Read from local `data/stock-history/US_Stock_History.xlsx`; if that sheet is **not available**, falls back to the included Yahoo sheet `data/yahoo-stock-history/US_Stock_History.xlsx` — **no network** |

## Folder layout (maps 1:1 with GitHub)

```
rsu-fa-spot-rate/
├── run_app.py                  # start the desktop app
├── requirements.txt            # openpyxl, pdfplumber
├── app/
│   ├── core.py                 # offline engine + FA spot-date rule
│   └── gui.py                  # Tkinter UI (auto-maps the data folder)
├── tests/test_core.py          # offline test suite (14 tests)
└── data/                       # ← same folder names as the GitHub exchange-rate repo
    ├── stock-history/US_Stock_History.xlsx          (primary price sheets, per-ticker)
    ├── yahoo-stock-history/US_Stock_History.xlsx    (fallback price sheets, per-ticker)
    ├── SBI-TT-rate/<CCC>.xlsx                       (31 currencies, SBI TT BUY — primary FX)
    └── RBI-reference-rate/<CCC>.xlsx                (7 currencies, RBI reference — flagged fallback)
```

**No path mapping is required.** The app resolves `data/` automatically relative to
`run_app.py`, and also accepts a verbatim `exchange rate/data/` folder — so a download
from GitHub drops straight in:

- Download the [exchange-rate repository](https://github.com/naimesharena/exchange-rate)
  (or just its `exchange rate/data` folder) and place it beside `run_app.py` as
  `data/` (or keep the `exchange rate/` folder name — both are auto-detected).
- Ticker worksheets map automatically by name (`AMD→AMD`, `QCOM→QCOM`, …).
- Currency workbooks map automatically (`USD→data/SBI-TT-rate/USD.xlsx`, …).

To refresh rates/stocks later, overwrite the files inside `data/` with a fresh GitHub
download — the code never needs editing.

## Run

```bash
python -m pip install -r requirements.txt
python run_app.py
```

1. The status bar shows `Offline data folder ready: …/data` on startup (stock sheets
   are already mapped).
2. Add G&L / ByStatus / PDF inputs (optional), pick the FY year, click **Generate**.

Everything runs from disk; the app makes **no HTTP requests** (no GitHub, no Stooq,
no Yahoo).

## Tests

```bash
python -m unittest discover -s tests -v
```

Covers: bundled-folder auto-detection, GitHub-layout acceptance, stock-history →
Yahoo-sheet fallback, SBI-primary/RBI-fallback FX priority, and the FA spot-date rule
(asserting same-day rates are used for FA while Capital Gains keeps the month-end rule).

## Review notes

- Schedule FA spot-date values use the latest SBI TT BUY on/before each date (weekend/
  holiday fallback is inherent to the on-or-before lookup). RBI reference is used only
  when no prior SBI quote exists and is flagged in the Error Report.
- This remains a draft working-paper tool, not a tax filing product; validate all
  schedules and conversion rules with a qualified professional before use.
