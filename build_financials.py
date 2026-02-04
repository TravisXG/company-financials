#!/usr/bin/env python3
import argparse
import csv
import datetime as dt
import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook

USER_AGENT = "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/121.0 Safari/537.36"

TARGET_METRICS = [
    "Period Ending",
    "Revenue",
    "Revenue Growth (YoY)",
    "ΔRevenue Growth (pp)",
    "Gross Profit",
    "Gross Profit (YoY)",
    "Operating Income",
    "Free Cash Flow",
    "Free Cash Flow Per Share",
    "EPS (Diluted) GAAP",
    "EPS Growth",
    "EPS Non-GAAP",
    "Gross Margin",
    "Operating Margin",
    "Profit Margin",
    "Free Cash Flow Margin",
    "Shares Outstanding (Diluted)",
    "Shares Change (YoY)",
]

PERCENT_METRICS = {
    "Revenue Growth (YoY)",
    "Gross Profit (YoY)",
    "EPS Growth",
    "Gross Margin",
    "Operating Margin",
    "Profit Margin",
    "Free Cash Flow Margin",
    "Shares Change (YoY)",
    "ΔRevenue Growth (pp)",
}

# Mapping of normalized labels to canonical metric names for stockanalysis tables
STOCKANALYSIS_LABEL_MAP = {
    "revenue": "Revenue",
    "revenue growth yoy": "Revenue Growth (YoY)",
    "gross profit": "Gross Profit",
    "gross profit yoy": "Gross Profit (YoY)",
    "operating income": "Operating Income",
    "free cash flow": "Free Cash Flow",
    "free cash flow per share": "Free Cash Flow Per Share",
    "eps diluted": "EPS (Diluted) GAAP",
    "eps growth": "EPS Growth",
    "gross margin": "Gross Margin",
    "operating margin": "Operating Margin",
    "profit margin": "Profit Margin",
    "free cash flow margin": "Free Cash Flow Margin",
    "shares outstanding diluted": "Shares Outstanding (Diluted)",
    "diluted shares outstanding": "Shares Outstanding (Diluted)",
    "shares change yoy": "Shares Change (YoY)",
}

# Aliases for best-effort 10-K parsing
TENK_LABEL_ALIASES = {
    "Revenue": [
        "revenue",
        "net sales",
        "total net sales",
        "net revenue",
        "total revenue",
        "sales",
    ],
    "Gross Profit": ["gross profit"],
    "Operating Income": ["operating income", "income from operations"],
    "Net Income": ["net income", "net earnings", "net loss"],
    "EPS (Diluted) GAAP": [
        "eps diluted",
        "earnings per share diluted",
        "net income per share diluted",
    ],    "Operating Cash Flow": [
        "net cash provided by operating activities",
        "net cash provided by operating activity",
        "net cash from operating activities",
        "cash flows from operating activities",
        "net cash from operations",
    ],
    "Capital Expenditures": [
        "payments for property, plant and equipment",
        "capital expenditures",
        "additions to property and equipment",
        "purchase of property and equipment",
        "purchases of property, plant and equipment",
    ],
}

YEAR_RE = re.compile(r"(20\d{2})")


def normalize_label(text: str) -> str:
    text = text.replace("\xa0", " ")
    text = re.sub(r"\s+", " ", text)
    text = text.strip().lower()
    text = re.sub(r"[^a-z0-9 %()&/-]+", " ", text)
    text = re.sub(r"\s+", " ", text)
    # remove punctuation-ish tokens that show up in headers
    text = text.replace("(", "").replace(")", "")
    return text.strip()


def parse_number(raw: str) -> Optional[float]:
    if raw is None:
        return None
    text = raw.replace("\xa0", " ").strip()
    if text in {"", "-", "—", "–", "—-", "--", "— —"}:
        return None
    is_percent = text.endswith("%")
    text = text.replace("%", "")
    # handle parentheses for negatives
    neg = False
    if text.startswith("(") and text.endswith(")"):
        neg = True
        text = text[1:-1]
    text = text.replace(",", "")
    # some cells have multiple hyphens or stray text
    text = re.sub(r"[^0-9.\-]", "", text)
    if text in {"", "-"}:
        return None
    try:
        val = float(text)
    except ValueError:
        return None
    if neg:
        val = -val
    if is_percent:
        val = val / 100.0
    return val


def extract_table_rows(table) -> List[List[str]]:
    rows = []
    for tr in table.find_all("tr"):
        cells = tr.find_all(["th", "td"])
        if not cells:
            continue
        row = [c.get_text(" ", strip=True) for c in cells]
        rows.append(row)
    return rows


def find_year_header(rows: List[List[str]]) -> Tuple[Optional[int], Dict[int, int]]:
    for i, row in enumerate(rows):
        years = {}
        for idx, cell in enumerate(row):
            if not cell:
                continue
            m = YEAR_RE.search(cell)
            if m:
                years[idx] = int(m.group(1))
            elif cell.strip().upper() == "TTM":
                years[idx] = -1
        if len([y for y in years.values() if y != -1]) >= 2:
            return i, years
    return None, {}


def fetch_stockanalysis_income_statement(ticker: str, session: requests.Session) -> str:
    url = f"https://stockanalysis.com/stocks/{ticker.lower()}/financials/"
    resp = session.get(url, headers={"User-Agent": USER_AGENT}, timeout=30)
    resp.raise_for_status()
    return resp.text


def compute_yoy(data: Dict[int, Dict[str, Optional[float]]], base_metric: str, target_metric: str) -> None:
    years_sorted = sorted([y for y in data.keys()])
    for i in range(1, len(years_sorted)):
        year = years_sorted[i]
        prev_year = years_sorted[i - 1]
        curr = data.get(year, {}).get(base_metric)
        prev = data.get(prev_year, {}).get(base_metric)
        if curr is None or prev in (None, 0):
            continue
        if data.get(year, {}).get(target_metric) is None:
            data.setdefault(year, {})[target_metric] = curr / prev - 1


def clean_period_ending(raw: str) -> str:
    # Keep the full date part if both FY label and date are present
    m = re.search(r"([A-Za-z]{3,9} \d{1,2}, \d{4})", raw)
    if m:
        return m.group(1).strip()
    return raw.strip()


def extract_period_ending(rows: List[List[str]], col_years: Dict[int, int], data: Dict[int, Dict[str, Optional[float]]]) -> None:
    target = 'period ending'
    for row in rows:
        if not row:
            continue
        if any(normalize_label(c) == target for c in row):
            for col_idx, year in col_years.items():
                if col_idx < len(row):
                    val = row[col_idx].strip()
                    if val:
                        data.setdefault(year, {})['Period Ending'] = clean_period_ending(val)
            return


def parse_stockanalysis(html: str, start_year: int) -> Dict[int, Dict[str, Optional[float]]]:
    soup = BeautifulSoup(html, "html.parser")
    table = None
    for t in soup.find_all("table"):
        if t.find(string=re.compile(r"Fiscal Year", re.I)):
            table = t
            break
    if table is None:
        raise ValueError("Could not find financials table")

    rows = extract_table_rows(table)
    header_idx, year_map = find_year_header(rows)
    if header_idx is None:
        raise ValueError("Could not find year header row")

    # Filter to FY columns
    col_years = {idx: year for idx, year in year_map.items() if year >= start_year}

    data: Dict[int, Dict[str, Optional[float]]] = {}
    extract_period_ending(rows, col_years, data)
    for row in rows[header_idx + 1 :]:
        if len(row) < 2:
            continue
        label_raw = row[0]
        label_norm = normalize_label(label_raw)
        metric = STOCKANALYSIS_LABEL_MAP.get(label_norm)
        if not metric:
            continue
        for col_idx, year in col_years.items():
            if col_idx >= len(row):
                continue
            val = parse_number(row[col_idx])
            data.setdefault(year, {})[metric] = val

    # compute delta revenue growth in percentage points
    years_sorted = sorted([y for y in data.keys() if y >= start_year])
    for i in range(1, len(years_sorted)):
        year = years_sorted[i]
        prev_year = years_sorted[i - 1]
        curr = data.get(year, {}).get("Revenue Growth (YoY)")
        prev = data.get(prev_year, {}).get("Revenue Growth (YoY)")
        if curr is None or prev is None:
            delta = None
        else:
            delta = curr - prev
        data.setdefault(year, {})["ΔRevenue Growth (pp)"] = delta

    # Fill missing YoY metrics if not provided
    compute_yoy(data, "Gross Profit", "Gross Profit (YoY)")
    compute_yoy(data, "EPS (Diluted) GAAP", "EPS Growth")
    compute_yoy(data, "Shares Outstanding (Diluted)", "Shares Change (YoY)")

    # EPS Non-GAAP not available on stockanalysis income statement
    for year in years_sorted:
        data.setdefault(year, {}).setdefault("EPS Non-GAAP", None)

    return data


def detect_units(text: str) -> Optional[str]:
    t = text.lower()
    if "in millions" in t or "millions" in t:
        return "millions"
    if "in thousands" in t or "thousands" in t:
        return "thousands"
    return None


def parse_tenk_tables(html: str) -> Tuple[List[List[List[str]]], Optional[str]]:
    soup = BeautifulSoup(html, "html.parser")
    units = detect_units(soup.get_text(" ", strip=True))
    tables = []
    for t in soup.find_all("table"):
        rows = extract_table_rows(t)
        if rows:
            tables.append(rows)
    return tables, units


def score_table_for_labels(rows: List[List[str]], aliases: List[str]) -> int:
    score = 0
    for row in rows:
        if not row:
            continue
        label = normalize_label(row[0])
        for a in aliases:
            if label == a:
                score += 2
            elif a in label:
                score += 1
    return score


def find_best_table(tables: List[List[List[str]]], label_aliases: List[str]) -> Optional[List[List[str]]]:
    best = None
    best_score = 0
    for rows in tables:
        score = score_table_for_labels(rows, label_aliases)
        if score > best_score:
            best_score = score
            best = rows
    if best_score == 0:
        return None
    return best


def parse_table_values(rows: List[List[str]], start_year: int) -> Tuple[Dict[int, Dict[str, float]], Dict[int, int]]:
    header_idx, year_map = find_year_header(rows)
    if header_idx is None:
        return {}, {}
    col_years = {idx: year for idx, year in year_map.items() if year >= start_year}
    data: Dict[int, Dict[str, float]] = {}
    for row in rows[header_idx + 1 :]:
        if len(row) < 2:
            continue
        label = normalize_label(row[0])
        for col_idx, year in col_years.items():
            if col_idx >= len(row):
                continue
            val = parse_number(row[col_idx])
            if val is None:
                continue
            data.setdefault(year, {})[label] = val
    return data, col_years


def extract_tenk_metrics(ticker: str, sec_root: Path, start_year: int) -> Tuple[Dict[int, Dict[str, Optional[float]]], Dict[int, str]]:
    ticker_dir = sec_root / ticker / "10-K"
    metrics: Dict[int, Dict[str, Optional[float]]] = {}
    sources: Dict[int, str] = {}

    if not ticker_dir.exists():
        return metrics, sources

    tenk_files = sorted(ticker_dir.glob("*_10K.htm"))
    for fp in tenk_files:
        m = re.search(r"_(20\d{2})_10K", fp.name)
        if not m:
            continue
        year = int(m.group(1))
        if year < start_year:
            continue
        html = fp.read_text(errors="ignore")
        tables, units = parse_tenk_tables(html)

        # income statement table
        income_aliases = []
        for key in ["Revenue", "Gross Profit", "Operating Income", "Net Income", "EPS (Diluted) GAAP"]:
            income_aliases.extend(TENK_LABEL_ALIASES[key])
        income_rows = find_best_table(tables, income_aliases)

        if income_rows:
            income_data, _ = parse_table_values(income_rows, start_year)
            # map from aliases to canonical labels
            for y, row_vals in income_data.items():
                for canon, aliases in TENK_LABEL_ALIASES.items():
                    if canon in {"Operating Cash Flow", "Capital Expenditures"}:
                        continue
                    for a in aliases:
                        if a in row_vals:
                            metrics.setdefault(y, {})[canon] = row_vals[a]
                            break

        # cash flow table for FCF
        cash_aliases = TENK_LABEL_ALIASES["Operating Cash Flow"] + TENK_LABEL_ALIASES["Capital Expenditures"]
        cash_rows = find_best_table(tables, cash_aliases)
        if cash_rows:
            cash_data, _ = parse_table_values(cash_rows, start_year)
            for y, row_vals in cash_data.items():
                ocf = None
                capex = None
                for a in TENK_LABEL_ALIASES["Operating Cash Flow"]:
                    if a in row_vals:
                        ocf = row_vals[a]
                        break
                for a in TENK_LABEL_ALIASES["Capital Expenditures"]:
                    if a in row_vals:
                        capex = row_vals[a]
                        break
                if ocf is not None and capex is not None:
                    # if capex is negative, subtracting negative adds
                    fcf = ocf - capex
                    metrics.setdefault(y, {})["Free Cash Flow"] = fcf

        if units:
            metrics.setdefault(year, {})["_units"] = units

        sources[year] = str(fp)

    return metrics, sources


def to_millions(val: Optional[float], units: Optional[str]) -> Optional[float]:
    if val is None:
        return None
    if units == "thousands":
        return val / 1000.0
    return val


def read_existing_stockanalysis(out_path: Path) -> Tuple[Dict[int, Dict[str, Optional[float]]], List[int]]:
    if not out_path.exists():
        return {}, []
    wb = load_workbook(out_path, data_only=True)
    if 'StockAnalysis' not in wb.sheetnames:
        return {}, []
    ws = wb['StockAnalysis']
    header = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    years = []
    for v in header[1:]:
        try:
            years.append(int(v))
        except Exception:
            continue
    data: Dict[int, Dict[str, Optional[float]]] = {}
    for row in ws.iter_rows(min_row=2):
        metric = row[0].value
        if not metric:
            continue
        for idx, year in enumerate(years, start=1):
            val = row[idx].value
            if val is None:
                continue
            data.setdefault(year, {})[str(metric)] = val
    return data, years


def merge_stock_data(new_data: Dict[int, Dict[str, Optional[float]]], existing: Dict[int, Dict[str, Optional[float]]]) -> Dict[int, Dict[str, Optional[float]]]:
    merged: Dict[int, Dict[str, Optional[float]]] = {}
    for year, vals in new_data.items():
        merged.setdefault(year, {}).update(vals)
    # existing values win (do not overwrite)
    for year, vals in existing.items():
        for metric, val in vals.items():
            if val is None:
                continue
            merged.setdefault(year, {})[metric] = val
    return merged


def recompute_growths(data: Dict[int, Dict[str, Optional[float]]]) -> None:
    years_sorted = sorted(data.keys())
    for i in range(1, len(years_sorted)):
        year = years_sorted[i]
        prev_year = years_sorted[i - 1]
        curr = data.get(year, {}).get('Revenue Growth (YoY)')
        prev = data.get(prev_year, {}).get('Revenue Growth (YoY)')
        if data.get(year, {}).get('ΔRevenue Growth (pp)') is None:
            if curr is None or prev is None:
                delta = None
            else:
                delta = curr - prev
            data.setdefault(year, {})['ΔRevenue Growth (pp)'] = delta
    compute_yoy(data, 'Gross Profit', 'Gross Profit (YoY)')
    compute_yoy(data, 'EPS (Diluted) GAAP', 'EPS Growth')
    compute_yoy(data, 'Shares Outstanding (Diluted)', 'Shares Change (YoY)')


def write_excel(out_path: Path, years: List[int], stock: Dict[int, Dict[str, Optional[float]]], tenk: Dict[int, Dict[str, Optional[float]]], tenk_sources: Dict[int, str]):
    wb = Workbook()

    # StockAnalysis sheet (years as columns)
    ws = wb.active
    ws.title = "StockAnalysis"
    ws.append(["Metric"] + years)
    for metric in TARGET_METRICS:
        row = [metric]
        for y in years:
            row.append(stock.get(y, {}).get(metric))
        ws.append(row)

    # Apply percent formatting where applicable
    percent_format = "0.00%"
    for i, metric in enumerate(TARGET_METRICS, start=2):
        if metric in PERCENT_METRICS:
            for col in range(2, 2 + len(years)):
                ws.cell(row=i, column=col).number_format = percent_format

    # 10K Compare sheet (years as columns)
    ws2 = wb.create_sheet("10K_Compare")
    compare_metrics = [
        "Revenue",
        "Gross Profit",
        "Operating Income",
        "Free Cash Flow",
        "EPS (Diluted) GAAP",
        "Shares Outstanding (Diluted)",
    ]

    ws2.append(["Metric"] + years)

    for m in compare_metrics:
        # StockAnalysis row
        row_sa = [f"{m} (StockAnalysis)"]
        for y in years:
            row_sa.append(stock.get(y, {}).get(m))
        ws2.append(row_sa)

        # 10-K row
        row_10k = [f"{m} (10-K)"]
        for y in years:
            units = tenk.get(y, {}).get("_units")
            val = tenk.get(y, {}).get(m)
            row_10k.append(to_millions(val, units))
        ws2.append(row_10k)

        # Delta row
        row_delta = [f"{m} Δ"]
        for y in years:
            s = stock.get(y, {}).get(m)
            units = tenk.get(y, {}).get("_units")
            t = to_millions(tenk.get(y, {}).get(m), units)
            if s is None or t is None:
                row_delta.append(None)
            else:
                row_delta.append(s - t)
        ws2.append(row_delta)

    # 10-K file row
    row_file = ["10-K File"]
    for y in years:
        row_file.append(tenk_sources.get(y))
    ws2.append(row_file)

    # Meta sheet
    ws3 = wb.create_sheet("Meta")
    ws3.append(["Generated At", dt.datetime.now().isoformat()])
    ws3.append(["StockAnalysis URL Template", "https://stockanalysis.com/stocks/{ticker}/financials/"])
    ws3.append(["Units (StockAnalysis)", "Millions USD (per site)"])
    ws3.append(["Notes", "10-K parsing is best-effort; units inferred if possible."])

    wb.save(out_path)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--tickers-csv", required=True)
    parser.add_argument("--sec-root", required=True)
    parser.add_argument("--out-dir", required=True)
    parser.add_argument("--start-year", type=int, default=2020)
    parser.add_argument("--limit", type=int, default=None, help="Optional limit on tickers for testing")
    args = parser.parse_args()

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    # read tickers
    tickers = []
    with open(args.tickers_csv, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for row in reader:
            t = (row.get("Ticker") or "").strip().upper()
            if t:
                tickers.append(t)
    if args.limit:
        tickers = tickers[: args.limit]

    session = requests.Session()

    for i, ticker in enumerate(tickers, 1):
        print(f"[{i}/{len(tickers)}] {ticker}")
        try:
            html = fetch_stockanalysis_income_statement(ticker, session)
            stock_data = parse_stockanalysis(html, args.start_year)
        except Exception as e:
            print(f"  StockAnalysis fetch/parse failed: {e}")
            continue

        tenk_data, tenk_sources = extract_tenk_metrics(ticker, Path(args.sec_root), args.start_year)

        out_path = out_dir / f"{ticker}.xlsx"
        existing_data, _ = read_existing_stockanalysis(out_path)
        stock_data = merge_stock_data(stock_data, existing_data)
        recompute_growths(stock_data)

        if existing_data:
            years = sorted(stock_data.keys())
        else:
            years = sorted({y for y in stock_data.keys() if y >= args.start_year})
        if not years:
            print("  No years found")
            continue

        write_excel(out_path, years, stock_data, tenk_data, tenk_sources)
        print(f"  wrote {out_path}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
