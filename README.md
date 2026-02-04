# Company Financials Automation v1.1

This repository contains a Python workflow that automates collecting financial metrics from stockanalysis.com, compares them against local 10‑K filings, and outputs a per‑ticker Excel file with clean, analysis‑ready formatting.

## Design Philosophy
- **Single source of truth for output**: each ticker generates one Excel file so downstream analysis stays modular.
- **Stockanalysis first, 10‑K as a check**: stockanalysis provides the primary dataset; local 10‑K files are used for best‑effort validation.
- **Readable and editable outputs**: metrics are rows, years are columns, and all percent metrics use proper percentage formatting.
- **Low friction**: no database, no UI — just a repeatable script with clear inputs/outputs.

## Workflow Overview
1. **Load ticker list** from the specified CSV (e.g. `Mega-Cap.csv`).
2. **Fetch stockanalysis financials** for each ticker.
3. **Parse metrics and Period Ending** from the financials table.
4. **Compute missing YoY metrics** (e.g., Gross Profit (YoY), EPS Growth, Shares Change (YoY)).
5. **Parse local 10‑K HTML** files and compute best‑effort values for validation.
6. **Write Excel output** with consistent formatting and comparison rows.

## Output Structure
Each ticker produces one `.xlsx` file in your output folder (e.g., `AAPL.xlsx`).

### Sheet 1: `StockAnalysis`
- **Rows**: metrics
- **Columns**: fiscal years (earliest on the left, latest on the right)
- Includes `Period Ending` as a string value from stockanalysis

### Sheet 2: `10K_Compare`
- For each metric (Revenue, Gross Profit, Operating Income, Free Cash Flow, EPS (Diluted) GAAP, Shares Outstanding (Diluted)):
  - StockAnalysis value
  - 10‑K value (best‑effort)
  - Delta (StockAnalysis − 10‑K)
- Includes a final row showing the 10‑K source file path

### Sheet 3: `Meta`
- Timestamp
- Source URL template
- Notes about units and parsing assumptions

## How to Run
### 1) Standard run (from FY2019)
```bash
python3 /Users/xingm/X_Github_Repos/Company_Financials/build_financials.py \
  --tickers-csv /Users/xingm/X_Github_Repos/SEC_Filings_Downloader/Mega-Cap.csv \
  --sec-root /Users/xingm/X_Github_Repos/SEC_Filings_Downloader \
  --out-dir /Users/xingm/X_Github_Repos/Company_Financials \
  --start-year 2019
```

### 2) Quick test (first 3 tickers only)
```bash
python3 /Users/xingm/X_Github_Repos/Company_Financials/build_financials.py \
  --tickers-csv /Users/xingm/X_Github_Repos/SEC_Filings_Downloader/Mega-Cap.csv \
  --sec-root /Users/xingm/X_Github_Repos/SEC_Filings_Downloader \
  --out-dir /Users/xingm/X_Github_Repos/Company_Financials \
  --start-year 2019 \
  --limit 3
```


## Incremental Updates (v1.1)
- If an Excel file already exists for a ticker, the script **merges new years** from stockanalysis without overwriting existing years.
- Existing years are preserved even if you run with a higher `--start-year`.
- YoY metrics are recomputed only when missing.

## Notes / Assumptions
- **Period Ending** is kept as a plain string (e.g., `Jun 30, 2021`).
- **Percent metrics** are stored as decimal values and formatted as `%` in Excel.
- **EPS Non‑GAAP** is not available on the stockanalysis financials page and remains blank.
- **10‑K parsing is best‑effort**, designed for validation, not a full XBRL extract.

---
**Version:** v1.1
