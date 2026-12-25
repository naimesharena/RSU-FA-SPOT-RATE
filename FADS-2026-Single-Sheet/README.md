# FADS 2026 – single-sheet stock report

This folder is an isolated copy for **DEEPAK KUMAR SINGH**. The original workbook, `FADS-2026/FADS_2026_Form_1_Stock_Report.xlsx`, is not modified.

## Deliverable

- **Workbook:** `output/FADS_2026_Single_Sheet_Report.xlsx`
- **Worksheet:** `FADS 2026` (the only worksheet; no hidden tabs)
- **Generator:** `code/single_report.py`
- **Dependencies:** `code/requirements.txt`
- **Copied inputs:** `inputs/broker/`, `inputs/market/`, `inputs/previous/`
- **Verification:** `tests/test_single_sheet.py`

The report keeps the original Form 1 columns and values, including the grouped total of **₹15,645,272.00**. It includes the actual stock-price dates, low/high/close and price used; the actual RBI date and rate; historical SBI dates/rates per acquisition and sale; all lots (including the excluded post-cutoff acquisition); reconciliation, statements, source index, guide, settings and full selected stock/RBI/SBI histories. All formula references are on the same worksheet. There are no external-workbook formula links. Internal navigation links are at the top; clicking any section title returns to the top.

“Single sheet” means one Excel worksheet, not a one-page printout. The full audit histories are retained below the report and may span many printed pages.

## Run

From the repository root:

```bash
python -m pip install -r FADS-2026-Single-Sheet/code/requirements.txt
python FADS-2026-Single-Sheet/code/single_report.py
```

Or from this folder:

```bash
python -m pip install -r code/requirements.txt
python code/single_report.py
```

The default output is `output/FADS_2026_Single_Sheet_Report.xlsx`. The generator does not write into `code/` or `inputs/`. The copied inputs are exact copies of the 16 required source files; no input restructuring is required. The optional existing layout is also supported without moving files:

```bash
python FADS-2026-Single-Sheet/code/single_report.py --input-dir FADS-2026/source --holder "DEEPAK KUMAR SINGH" --output FADS-2026-Single-Sheet/output/existing-layout.xlsx
```

Use `--output` or `--output-dir` to choose a separate output location. `--market-dir` can override the bundled market files. `--source` explicitly selects the copied `inputs/` layout. The generator refuses to overwrite the original report or any source/code file.

## Verify

```bash
python -m unittest discover -s FADS-2026-Single-Sheet/tests -p 'test_*.py' -v
```

Tests generate a temporary workbook outside this folder and compare the single-sheet values and dates with the preserved original. They also check that there is exactly one visible worksheet, no cross-sheet/external formula references, and that all 16 copied inputs are byte-identical to the original source copies.
