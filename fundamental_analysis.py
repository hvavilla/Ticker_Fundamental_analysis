"""
Fundamental Analysis Tool
=========================
Pulls latest data from Yahoo Finance for a list of tickers and produces
the ratio tables from our learning sessions, with an auto-interpretation
column based on the rules of thumb we covered.

Usage:
    python fundamental_analysis.py NVDA AVGO AAPL
    python fundamental_analysis.py NVDA AVGO --quarters 8
    python fundamental_analysis.py NVDA --quarters 6 --csv results.csv

Requires:
    pip install yfinance pandas tabulate openpyxl
"""

import argparse
import os
import re
import sys
from datetime import date

import pandas as pd

try:
    import yfinance as yf
except ImportError:
    sys.exit("yfinance is not installed. Run:  pip install yfinance")

try:
    from tabulate import tabulate
    HAVE_TABULATE = True
except ImportError:
    HAVE_TABULATE = False


# ----------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------

def fmt_num(x, pct=False, money=False):
    """Format a number for display; return '-' when missing."""
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return "-"
    if pct:
        return f"{x * 100:,.1f}%"
    if money:
        absx = abs(x)
        if absx >= 1e12:
            return f"${x / 1e12:,.2f}T"
        if absx >= 1e9:
            return f"${x / 1e9:,.1f}B"
        if absx >= 1e6:
            return f"${x / 1e6:,.1f}M"
        return f"${x:,.0f}"
    return f"{x:,.2f}"


def safe_div(a, b):
    try:
        if a is None or b in (None, 0) or pd.isna(a) or pd.isna(b):
            return None
        return a / b
    except Exception:
        return None


def first_row_value(df, candidates):
    """Return the first matching row label's most-recent value from a
    financial-statement DataFrame (columns = periods, newest first)."""
    if df is None or df.empty:
        return None
    for label in candidates:
        if label in df.index:
            series = df.loc[label].dropna()
            if len(series):
                return float(series.iloc[0])
    return None


def read_watchlist(path):
    """Return (tickers, category_order, ticker_category).

    .xlsx files must have 'Category' and 'Ticker' columns in their header
    row; rows are read top to bottom, so both ticker order and category
    order in the report follow the sheet. .txt files (one ticker per
    line, '#' lines ignored) have no categories and are grouped into a
    single 'Watchlist' bucket.
    """
    ext = os.path.splitext(path)[1].lower()
    tickers = []
    ticker_category = {}
    category_order = []

    if ext in (".xlsx", ".xlsm"):
        try:
            import openpyxl
        except ImportError:
            sys.exit("openpyxl is not installed. Run:  pip install openpyxl")
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return tickers, category_order, ticker_category
        header = [str(h).strip().lower() if h else "" for h in rows[0]]
        try:
            cat_idx = header.index("category")
            tick_idx = header.index("ticker")
        except ValueError:
            sys.exit(f"'{path}' must have 'Category' and 'Ticker' columns "
                     f"in its header row.")
        for row in rows[1:]:
            if row is None or tick_idx >= len(row) or not row[tick_idx]:
                continue
            ticker = str(row[tick_idx]).strip().upper()
            if not ticker:
                continue
            category = "Uncategorized"
            if cat_idx < len(row) and row[cat_idx]:
                category = str(row[cat_idx]).strip()
            if category not in category_order:
                category_order.append(category)
            ticker_category[ticker] = category
            tickers.append(ticker)
    else:
        with open(path) as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#"):
                    continue
                ticker = line.upper()
                tickers.append(ticker)
                ticker_category[ticker] = "Watchlist"
        if tickers:
            category_order.append("Watchlist")

    return tickers, category_order, ticker_category


def slugify(text):
    return re.sub(r"[^a-z0-9]+", "-", text.lower()).strip("-") or "category"


# ----------------------------------------------------------------------
# Interpretation rules (the "rules of thumb" from our sessions)
# ----------------------------------------------------------------------

def interpret(metric, value):
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return "no data"

    if metric == "P/E (trailing)":
        if value < 0:
            return "negative earnings"
        if value < 15:
            return "cheap vs market"
        if value <= 30:
            return "around market average"
        return "premium pricing - needs growth to justify"

    if metric == "P/E (forward)":
        if value < 0:
            return "losses expected"
        if value < 15:
            return "cheap on estimates"
        if value <= 25:
            return "reasonable on estimates"
        return "expensive even on estimates"

    if metric == "PEG":
        if value < 0:
            return "negative growth - ratio breaks"
        if value < 1:
            return "growth looks cheap"
        if value <= 2:
            return "fairly priced for growth"
        return "expensive for the growth"

    if metric == "Net margin":
        if value > 0.20:
            return "strong pricing power"
        if value > 0.10:
            return "healthy"
        if value > 0:
            return "thin - check industry norm"
        return "losing money"

    if metric == "Gross margin":
        if value > 0.50:
            return "high pricing power"
        if value > 0.30:
            return "decent"
        return "low - commodity-like"

    if metric == "ROE":
        if value > 0.40:
            return "exceptional - check buyback inflation"
        if value > 0.15:
            return "good efficiency"
        if value > 0:
            return "mediocre"
        return "destroying equity"

    if metric == "Debt/Equity":
        if value < 0.5:
            return "conservative"
        if value <= 1.0:
            return "manageable - check cash flow"
        return "heavy - check interest coverage"

    if metric == "Current ratio":
        if value >= 1.5:
            return "comfortable"
        if value >= 1.0:
            return "adequate"
        return "warning - short-term strain"

    if metric == "P/S":
        if value < 1:
            return "classically cheap - check margins"
        if value <= 10:
            return "normal range - judge with margin"
        return "aggressive - needs fat margins"

    if metric == "P/B":
        if value < 1:
            return "below book - value or trap?"
        if value <= 5:
            return "typical"
        return "high - normal for IP-driven tech"

    if metric == "EV/EBITDA":
        if value < 10:
            return "cheap"
        if value <= 15:
            return "typical"
        if value <= 20:
            return "pricey"
        return "expensive"

    if metric == "FCF vs earnings":
        # value = FCF / net income
        if value > 0.8:
            return "cash tracks earnings - honest"
        if value > 0.4:
            return "gap - check why"
        return "big gap - dig into accounting"

    if metric == "Capex % of revenue":
        if value < 0.05:
            return "asset-light business"
        if value <= 0.15:
            return "moderate reinvestment"
        return "capital-heavy - check if growth follows"

    if metric == "Revenue growth (YoY)":
        if value > 0.30:
            return "very fast"
        if value > 0.10:
            return "solid"
        if value > 0:
            return "slow"
        return "shrinking"

    if metric == "Dividend payout":
        if value == 0:
            return "no dividend - reinvests all"
        if value < 0.5:
            return "room to grow dividend"
        if value <= 0.8:
            return "moderate"
        return "stretched"

    return ""


# ----------------------------------------------------------------------
# Core analysis
# ----------------------------------------------------------------------

def analyze_ticker(ticker_symbol, quarters):
    """Return (snapshot_rows, quarterly_df) for one ticker."""
    tk = yf.Ticker(ticker_symbol)
    info = tk.info or {}

    name = info.get("shortName", ticker_symbol)
    price = info.get("currentPrice") or info.get("regularMarketPrice")
    market_cap = info.get("marketCap")

    # --- Statements ---------------------------------------------------
    q_inc = tk.quarterly_income_stmt
    q_bal = tk.quarterly_balance_sheet
    q_cf = tk.quarterly_cashflow

    # --- Snapshot metrics (mostly from .info, with fallbacks) ---------
    trailing_pe = info.get("trailingPE")
    forward_pe = info.get("forwardPE")
    peg = info.get("trailingPegRatio") or info.get("pegRatio")
    net_margin = info.get("profitMargins")
    gross_margin = info.get("grossMargins")
    roe = info.get("returnOnEquity")
    ps = info.get("priceToSalesTrailing12Months")
    pb = info.get("priceToBook")
    current_ratio = info.get("currentRatio")
    ev_ebitda = info.get("enterpriseToEbitda")
    payout = info.get("payoutRatio")
    rev_growth = info.get("revenueGrowth")  # YoY, most recent quarter

    # Debt/equity: yfinance reports it as a percentage (e.g. 74.5)
    de = info.get("debtToEquity")
    if de is not None and de > 5:
        de = de / 100.0

    # FCF honesty check: FCF / net income (trailing)
    fcf = info.get("freeCashflow")
    net_income = info.get("netIncomeToCommon")
    fcf_vs_earnings = safe_div(fcf, net_income)

    # Book value per share ("fair value floor" - accounting net assets)
    book_value_ps = info.get("bookValue")

    # Capital expenditure: sum of the last 4 quarters from the cash flow
    # statement (reported as negative numbers = cash going out)
    capex_ttm = None
    if q_cf is not None and not q_cf.empty:
        for label in ["Capital Expenditure", "Capital Expenditures"]:
            if label in q_cf.index:
                series = q_cf.loc[label].dropna()
                if len(series):
                    capex_ttm = float(series.iloc[:4].sum())
                break
    capex_pct_rev = None
    total_rev = info.get("totalRevenue")
    if capex_ttm is not None and total_rev:
        capex_pct_rev = abs(capex_ttm) / total_rev

    snapshot = [
        ("Price", fmt_num(price, money=True), ""),
        ("Market cap", fmt_num(market_cap, money=True), ""),
        ("Book value / share", fmt_num(book_value_ps, money=True),
         "accounting net assets per share - compare with price via P/B"),
        ("P/E (trailing)", fmt_num(trailing_pe),
         interpret("P/E (trailing)", trailing_pe)),
        ("P/E (forward)", fmt_num(forward_pe),
         interpret("P/E (forward)", forward_pe)),
        ("PEG", fmt_num(peg), interpret("PEG", peg)),
        ("Gross margin", fmt_num(gross_margin, pct=True),
         interpret("Gross margin", gross_margin)),
        ("Net margin", fmt_num(net_margin, pct=True),
         interpret("Net margin", net_margin)),
        ("ROE", fmt_num(roe, pct=True), interpret("ROE", roe)),
        ("Debt/Equity", fmt_num(de), interpret("Debt/Equity", de)),
        ("Current ratio", fmt_num(current_ratio),
         interpret("Current ratio", current_ratio)),
        ("Free cash flow", fmt_num(fcf, money=True), ""),
        ("Capex (TTM)",
         fmt_num(abs(capex_ttm) if capex_ttm is not None else None,
                 money=True),
         "investment in equipment/factories - already subtracted in FCF"),
        ("Capex % of revenue", fmt_num(capex_pct_rev, pct=True),
         interpret("Capex % of revenue", capex_pct_rev)),
        ("FCF vs earnings", fmt_num(fcf_vs_earnings),
         interpret("FCF vs earnings", fcf_vs_earnings)),
        ("P/S", fmt_num(ps), interpret("P/S", ps)),
        ("P/B", fmt_num(pb), interpret("P/B", pb)),
        ("EV/EBITDA", fmt_num(ev_ebitda),
         interpret("EV/EBITDA", ev_ebitda)),
        ("Revenue growth (YoY)", fmt_num(rev_growth, pct=True),
         interpret("Revenue growth (YoY)", rev_growth)),
        ("Dividend payout", fmt_num(payout, pct=True),
         interpret("Dividend payout", payout)),
    ]

    # --- Quarterly staircase ------------------------------------------
    quarterly = build_quarterly_table(q_inc, q_cf, quarters)

    return name, snapshot, quarterly


def build_quarterly_table(q_inc, q_cf, quarters):
    """Income-statement staircase per quarter + growth rates."""
    if q_inc is None or q_inc.empty:
        return None

    cols = list(q_inc.columns)[:quarters]
    rows = []
    for col in cols:
        period = col.strftime("%Y-%m") if hasattr(col, "strftime") else str(col)

        def get(labels):
            for label in labels:
                if label in q_inc.index:
                    v = q_inc.at[label, col]
                    if pd.notna(v):
                        return float(v)
            return None

        revenue = get(["Total Revenue", "Operating Revenue"])
        gross = get(["Gross Profit"])
        op = get(["Operating Income", "EBIT"])
        net = get(["Net Income", "Net Income Common Stockholders"])

        fcf_q = None
        capex_q = None
        if q_cf is not None and not q_cf.empty and col in q_cf.columns:
            for label in ["Free Cash Flow"]:
                if label in q_cf.index and pd.notna(q_cf.at[label, col]):
                    fcf_q = float(q_cf.at[label, col])
                    break
            for label in ["Capital Expenditure", "Capital Expenditures"]:
                if label in q_cf.index and pd.notna(q_cf.at[label, col]):
                    capex_q = abs(float(q_cf.at[label, col]))
                    break

        rows.append({
            "Quarter": period,
            "Revenue": revenue,
            "Gross profit": gross,
            "Operating profit": op,
            "Net income": net,
            "Free cash flow": fcf_q,
            "Capex": capex_q,
            "Net margin": safe_div(net, revenue),
        })

    df = pd.DataFrame(rows)

    # Quarter-over-quarter revenue growth (data is newest-first)
    growth = []
    for i in range(len(df)):
        if i + 1 < len(df):
            growth.append(safe_div(
                (df.at[i, "Revenue"] or 0) - (df.at[i + 1, "Revenue"] or 0),
                df.at[i + 1, "Revenue"]))
        else:
            growth.append(None)
    df["Rev growth QoQ"] = growth
    return df


def format_quarterly(df):
    disp = df.copy()
    for col in ["Revenue", "Gross profit", "Operating profit",
                "Net income", "Free cash flow", "Capex"]:
        disp[col] = disp[col].map(lambda v: fmt_num(v, money=True))
    disp["Net margin"] = disp["Net margin"].map(lambda v: fmt_num(v, pct=True))
    disp["Rev growth QoQ"] = disp["Rev growth QoQ"].map(
        lambda v: fmt_num(v, pct=True))
    return disp


def print_table(df_or_rows, headers):
    if HAVE_TABULATE:
        print(tabulate(df_or_rows, headers=headers, tablefmt="rounded_grid"))
    else:
        print(pd.DataFrame(df_or_rows, columns=headers).to_string(index=False))


# ----------------------------------------------------------------------
# HTML report
# ----------------------------------------------------------------------

def assess_class(text):
    """Map an assessment string to a css severity class."""
    t = (text or "").lower()
    if not t or t == "no data":
        return "na"
    bad = ["warning", "losing", "destroying", "shrinking", "stretched",
           "big gap", "trap", "negative", "strain", "expensive even",
           "heavy"]
    warn = ["premium", "check", "pricey", "aggressive", "expensive",
            "mediocre", "slow", "gap -", "moderate", "thin", "adequate",
            "commodity", "breaks", "high -"]
    good = ["cheap", "strong", "healthy", "comfortable", "conservative",
            "honest", "solid", "very fast", "good", "fair", "reasonable",
            "typical", "exceptional", "room to grow", "average",
            "reinvests", "normal range", "below book", "decent"]
    for kw in bad:
        if kw in t:
            return "bad"
    for kw in warn:
        if kw in t:
            return "warn"
    for kw in good:
        if kw in t:
            return "good"
    return "na"


def build_html_report(results, quarters_requested, category_order,
                       ticker_category):
    """results: list of (symbol, name, snapshot_rows, quarterly_df)."""
    today = date.today().strftime("%B %d, %Y")

    css = """
    :root { color-scheme:light dark;
            --ink:#182430; --mut:#5c6b7a; --line:#dbe3ea; --bg:#f6f8fa;
            --card:#ffffff; --stripe:#fbfcfd; --rowhover:#eef2f6;
            --accent:#22384f; --accent-strong:#22384f;
            --good:#0d7a3f; --goodbg:#e3f4ea; --warn:#8a6100; --warnbg:#fdf3d7;
            --bad:#b02a1e; --badbg:#fde5e2; --nabg:#eef1f4;
            --shadow:0 2px 8px rgba(20,30,45,.16); --ambient:none;
            --glow-good:none; --glow-warn:none; --glow-bad:none; }
    @media (prefers-color-scheme:dark) {
      :root { --ink:#e8edf3; --mut:#8fa3b8; --line:#22334a; --bg:#0a121c;
               --card:#121d2b; --stripe:#101926; --rowhover:#182534;
               --accent:#4fa8de; --accent-strong:#16233a;
               --good:#5cdb9b; --goodbg:rgba(92,219,155,.14); --warn:#e8c765;
               --warnbg:rgba(232,199,101,.14); --bad:#ff8367;
               --badbg:rgba(255,131,103,.14); --nabg:#182534;
               --shadow:0 1px 2px rgba(0,0,0,.35), 0 10px 28px -12px rgba(0,0,0,.55);
               --ambient:radial-gradient(1100px 460px at 12% -8%, rgba(79,168,222,.14), transparent 60%),
                         radial-gradient(760px 380px at 100% 0%, rgba(232,199,101,.05), transparent 55%);
               --glow-good:0 0 0 1px rgba(92,219,155,.20), 0 0 14px -4px rgba(92,219,155,.55);
               --glow-warn:0 0 0 1px rgba(232,199,101,.20), 0 0 14px -4px rgba(232,199,101,.55);
               --glow-bad:0 0 0 1px rgba(255,131,103,.20), 0 0 14px -4px rgba(255,131,103,.55); }
    }
    :root[data-theme="dark"] {
      color-scheme:dark;
      --ink:#e8edf3; --mut:#8fa3b8; --line:#22334a; --bg:#0a121c;
      --card:#121d2b; --stripe:#101926; --rowhover:#182534;
      --accent:#4fa8de; --accent-strong:#16233a;
      --good:#5cdb9b; --goodbg:rgba(92,219,155,.14); --warn:#e8c765;
      --warnbg:rgba(232,199,101,.14); --bad:#ff8367;
      --badbg:rgba(255,131,103,.14); --nabg:#182534;
      --shadow:0 1px 2px rgba(0,0,0,.35), 0 10px 28px -12px rgba(0,0,0,.55);
      --ambient:radial-gradient(1100px 460px at 12% -8%, rgba(79,168,222,.14), transparent 60%),
                radial-gradient(760px 380px at 100% 0%, rgba(232,199,101,.05), transparent 55%);
      --glow-good:0 0 0 1px rgba(92,219,155,.20), 0 0 14px -4px rgba(92,219,155,.55);
      --glow-warn:0 0 0 1px rgba(232,199,101,.20), 0 0 14px -4px rgba(232,199,101,.55);
      --glow-bad:0 0 0 1px rgba(255,131,103,.20), 0 0 14px -4px rgba(255,131,103,.55);
    }
    :root[data-theme="light"] {
      color-scheme:light;
      --ink:#182430; --mut:#5c6b7a; --line:#dbe3ea; --bg:#f6f8fa;
      --card:#ffffff; --stripe:#fbfcfd; --rowhover:#eef2f6;
      --accent:#22384f; --accent-strong:#22384f;
      --good:#0d7a3f; --goodbg:#e3f4ea; --warn:#8a6100; --warnbg:#fdf3d7;
      --bad:#b02a1e; --badbg:#fde5e2; --nabg:#eef1f4;
      --shadow:0 2px 8px rgba(20,30,45,.16); --ambient:none;
      --glow-good:none; --glow-warn:none; --glow-bad:none;
    }
    * { box-sizing:border-box; }
    @media (prefers-reduced-motion:reduce) { * { transition:none !important; animation:none !important; } }
    body { font-family:Georgia,'Times New Roman',serif; color:var(--ink);
           background-color:var(--bg); background-image:var(--ambient);
           background-attachment:fixed; margin:0; padding:32px 20px;
           transition:background-color .25s ease, color .25s ease; }
    .wrap { max-width:1060px; margin:0 auto; position:relative; }
    h1 { font-size:26px; margin:0 0 4px; text-wrap:balance; }
    .sub { color:var(--mut); font-size:14px; margin-bottom:14px; }
    .accent-bar { height:3px; width:84px; border-radius:3px; margin:0 0 26px;
                  background:linear-gradient(90deg, var(--accent-strong), var(--accent)); }
    h2 { font-size:19px; margin:34px 0 10px; border-bottom:2px solid var(--accent);
         padding-bottom:5px; }
    h3 { font-size:15px; margin:26px 0 8px; color:var(--accent); }
    h4 { font-size:14.5px; margin:18px 0 6px; font-weight:bold; }
    h5 { font-size:11.5px; margin:14px 0 6px; color:var(--mut);
         font-family:Verdana,Arial,sans-serif; text-transform:uppercase;
         letter-spacing:.04em; font-weight:normal; }
    .theme-toggle { position:fixed; top:18px; right:18px; z-index:20;
         width:38px; height:38px; border-radius:50%; border:1px solid var(--line);
         background:var(--card); color:var(--accent); cursor:pointer;
         display:flex; align-items:center; justify-content:center;
         box-shadow:var(--shadow); transition:transform .15s ease, background-color .25s ease; }
    .theme-toggle:hover { transform:translateY(-1px) scale(1.05); }
    .theme-toggle:focus-visible { outline:2px solid var(--accent); outline-offset:2px; }
    .theme-toggle svg { width:18px; height:18px; }
    .icon-sun { display:none; }
    .icon-moon { display:block; }
    @media (prefers-color-scheme:dark) {
      .icon-sun { display:block; } .icon-moon { display:none; }
    }
    :root[data-theme="dark"] .icon-sun { display:block; }
    :root[data-theme="dark"] .icon-moon { display:none; }
    :root[data-theme="light"] .icon-sun { display:none; }
    :root[data-theme="light"] .icon-moon { display:block; }
    .toc-wrap { position:sticky; top:0; z-index:10; background:var(--bg);
                margin:0 0 30px; padding:14px 0 10px; border-bottom:1px solid var(--line);
                transition:background-color .25s ease, border-color .25s ease; }
    .toc { display:flex; flex-wrap:wrap; gap:8px; margin:0; padding:0;
           list-style:none; }
    .toc a { display:inline-block; padding:5px 12px; border-radius:14px;
             background:var(--card); border:1px solid var(--line);
             color:var(--accent); text-decoration:none;
             font-family:Verdana,Arial,sans-serif; font-size:12px;
             transition:transform .12s ease, background-color .2s ease,
                        color .2s ease, border-color .2s ease; }
    .toc a:hover { transform:translateY(-1px); border-color:var(--accent); }
    .toc a.active { background:var(--accent-strong); color:#fff;
                    border-color:var(--accent-strong); }
    .table-wrap { overflow-x:auto; margin-bottom:8px;
                  -webkit-overflow-scrolling:touch; }
    table { border-collapse:collapse; width:100%; background:var(--card);
            font-size:13.5px; }
    th { background:var(--accent-strong); color:#fff; text-align:left; padding:7px 10px;
         white-space:nowrap; font-family:Verdana,Arial,sans-serif;
         font-size:11.5px; letter-spacing:.03em; }
    td { border:1px solid var(--line); padding:6px 10px;
         transition:background-color .15s ease; }
    tr:nth-child(even) td { background:var(--stripe); }
    tr:hover td { background:var(--rowhover); }
    td.num { font-variant-numeric:tabular-nums; text-align:right;
             white-space:nowrap;
             font-family:'SF Mono',Menlo,Consolas,'Courier New',monospace;
             font-size:13px; }
    .tag { display:inline-block; padding:1px 8px; border-radius:9px;
           font-family:Verdana,Arial,sans-serif; font-size:10.5px;
           transition:box-shadow .25s ease; }
    .good { color:var(--good); background:var(--goodbg); }
    .warn { color:var(--warn); background:var(--warnbg); }
    .bad  { color:var(--bad);  background:var(--badbg); }
    .na   { color:var(--mut);  background:var(--nabg); }
    .tag.good { box-shadow:var(--glow-good); }
    .tag.warn { box-shadow:var(--glow-warn); }
    .tag.bad  { box-shadow:var(--glow-bad); }
    /* hover tooltips in the summary table */
    .tip { position:relative; cursor:help;
           border-bottom:1px dotted var(--mut); }
    .tip::after { content:attr(data-a); position:absolute; left:50%;
           bottom:130%; transform:translateX(-50%); white-space:nowrap;
           padding:4px 10px; border-radius:6px; font-size:11px;
           font-family:Verdana,Arial,sans-serif; opacity:0;
           pointer-events:none; transition:opacity .12s; z-index:5;
           box-shadow:var(--shadow); }
    .tip:hover::after { opacity:1; }
    .tip.good::after { color:#04170d; background:var(--good); }
    .tip.warn::after { color:#3a2c00; background:#f5c944; }
    .tip.bad::after  { color:#2a0a05; background:var(--bad); }
    .tip.na::after   { color:#fff; background:var(--mut); }
    .tip.good { border-bottom-color:var(--good); }
    .tip.warn { border-bottom-color:var(--warn); }
    .tip.bad  { border-bottom-color:var(--bad); }
    .note { color:var(--mut); font-size:12.5px; margin:6px 0 0; }
    .disclaimer { margin-top:36px; padding:12px 16px; border-left:4px solid
                  var(--accent); background:var(--card); color:var(--mut);
                  font-size:12.5px; }
    """

    toggle_svg = """
    <button id='theme-toggle' class='theme-toggle' type='button'
            aria-label='Toggle dark mode'>
      <svg class='icon-sun' viewBox='0 0 24 24' fill='none' stroke='currentColor'
           stroke-width='1.8' stroke-linecap='round' stroke-linejoin='round'>
        <circle cx='12' cy='12' r='4'></circle>
        <path d='M12 2v2M12 20v2M4.2 4.2l1.4 1.4M18.4 18.4l1.4 1.4M2 12h2M20 12h2M4.2 19.8l1.4-1.4M18.4 5.6l1.4-1.4'></path>
      </svg>
      <svg class='icon-moon' viewBox='0 0 24 24' fill='none' stroke='currentColor'
           stroke-width='1.8' stroke-linecap='round' stroke-linejoin='round'>
        <path d='M20 14.5A8 8 0 1 1 9.5 4a6.5 6.5 0 0 0 10.5 10.5Z'></path>
      </svg>
    </button>
    """

    parts = ["<!DOCTYPE html><html><head><meta charset='utf-8'>",
             "<meta name='viewport' content='width=device-width, "
             "initial-scale=1'>",
             "<title>Fundamental Analysis Report</title>",
             f"<style>{css}</style></head><body><div class='wrap'>",
             toggle_svg,
             "<h1>Fundamental Analysis Report</h1>",
             f"<p class='sub'>Generated {today} &middot; data: Yahoo Finance "
             f"&middot; educational use only</p>",
             "<div class='accent-bar'></div>"]

    # ---- Group fetched results by category, preserving sheet order ----
    by_category = {}
    for r in results:
        cat = ticker_category.get(r[0], "Uncategorized")
        by_category.setdefault(cat, []).append(r)
    ordered_cats = [c for c in category_order if c in by_category]
    for c in by_category:
        if c not in ordered_cats:
            ordered_cats.append(c)
    multi_category = len(ordered_cats) > 1

    if multi_category:
        parts.append("<div class='toc-wrap'><ul class='toc'>")
        for cat in ordered_cats:
            parts.append(f"<li><a href='#sum-{slugify(cat)}'>{cat}</a></li>")
        parts.append("</ul></div>")

    # ---- Summary comparison, one table per category ----
    parts.append("<h2>Summary — Side-by-side Comparison</h2>")
    for cat in ordered_cats:
        cat_results = by_category[cat]
        if multi_category:
            parts.append(f"<h3 id='sum-{slugify(cat)}'>{cat}</h3>")
        metrics = [m for m, _, _ in cat_results[0][2]]
        header = "".join(f"<th>{sym}</th>" for sym, _, _, _ in cat_results)
        parts.append("<div class='table-wrap'>")
        parts.append(f"<table><tr><th>Metric</th>{header}</tr>")
        lookup = {sym: {m: (v, a) for m, v, a in snap}
                  for sym, _, snap, _ in cat_results}
        for m in metrics:
            cells = []
            for sym, _, _, _ in cat_results:
                v, a = lookup[sym].get(m, ("-", ""))
                if a:
                    cells.append(f"<td class='num'><span class='tip "
                                 f"{assess_class(a)}' data-a='{a}'>{v}"
                                 f"</span></td>")
                else:
                    cells.append(f"<td class='num'>{v}</td>")
            parts.append(f"<tr><td>{m}</td>{''.join(cells)}</tr>")
        parts.append("</table></div>")
    parts.append("<p class='note'>Hover over any underlined value to see "
                 "its assessment (green = favorable, amber = caution, "
                 "red = warning). Assessments are rule-of-thumb only; "
                 "always judge ratios against industry peers and the "
                 "company's own history.</p>")

    # ---- Per-company detail, grouped by category ----
    parts.append("<h2>Individual Company Analysis</h2>")
    for cat in ordered_cats:
        cat_results = by_category[cat]
        if multi_category:
            parts.append(f"<h3 id='det-{slugify(cat)}'>{cat}</h3>")
        for sym, name, snapshot, quarterly in cat_results:
            parts.append(f"<h4>{name} ({sym})</h4>")
            parts.append("<h5>Fundamental snapshot</h5>")
            parts.append("<div class='table-wrap'>")
            parts.append("<table><tr><th>Metric</th><th>Value</th>"
                         "<th>Assessment</th></tr>")
            for m, v, a in snapshot:
                tag = (f"<span class='tag {assess_class(a)}'>{a}</span>"
                       if a else "")
                parts.append(f"<tr><td>{m}</td><td class='num'>{v}</td>"
                             f"<td>{tag}</td></tr>")
            parts.append("</table></div>")

            if quarterly is not None and len(quarterly):
                if len(quarterly) < quarters_requested:
                    parts.append(f"<p class='note'>Requested "
                                 f"{quarters_requested} quarters; only "
                                 f"{len(quarterly)} available (newly listed "
                                 f"company or Yahoo history limit).</p>")
                parts.append(f"<h5>Income statement staircase — last "
                             f"{len(quarterly)} quarters (newest first)</h5>")
                disp = format_quarterly(quarterly)
                cols = list(disp.columns)
                parts.append("<div class='table-wrap'>")
                parts.append("<table><tr>" +
                             "".join(f"<th>{c}</th>" for c in cols) + "</tr>")
                for _, row in disp.iterrows():
                    tds = [f"<td>{row[cols[0]]}</td>"]
                    tds += [f"<td class='num'>{row[c]}</td>" for c in cols[1:]]
                    parts.append("<tr>" + "".join(tds) + "</tr>")
                parts.append("</table></div>")

    parts.append("<div class='disclaimer'>Educational tool only. Data "
                 "quality depends on Yahoo Finance and can lag or contain "
                 "errors, especially right after earnings. Ratios always "
                 "need context (industry, cycle, growth). Not investment "
                 "advice.</div>")
    parts.append("</div>")
    parts.append("""
    <script>
    (function () {
      var root = document.documentElement;
      var KEY = 'far-theme';
      var btn = document.getElementById('theme-toggle');

      function isDark() {
        var explicit = root.getAttribute('data-theme');
        if (explicit) return explicit === 'dark';
        return window.matchMedia('(prefers-color-scheme: dark)').matches;
      }
      function apply(theme) {
        if (theme) { root.setAttribute('data-theme', theme); }
        else { root.removeAttribute('data-theme'); }
      }

      apply(localStorage.getItem(KEY));
      if (btn) {
        btn.addEventListener('click', function () {
          var next = isDark() ? 'light' : 'dark';
          localStorage.setItem(KEY, next);
          apply(next);
        });
      }

      // Highlight the active category pill as its summary table scrolls by.
      var links = document.querySelectorAll('.toc a');
      if (links.length && 'IntersectionObserver' in window) {
        var map = {};
        links.forEach(function (a) { map[a.getAttribute('href').slice(1)] = a; });
        var headers = Object.keys(map)
          .map(function (id) { return document.getElementById(id); })
          .filter(Boolean);
        var observer = new IntersectionObserver(function (entries) {
          entries.forEach(function (entry) {
            if (!entry.isIntersecting) return;
            links.forEach(function (l) { l.classList.remove('active'); });
            map[entry.target.id].classList.add('active');
          });
        }, { rootMargin: '-15% 0px -75% 0px', threshold: 0 });
        headers.forEach(function (h) { observer.observe(h); });
      }
    })();
    </script>
    """)
    parts.append("</body></html>")
    return "\n".join(parts)


# ----------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Fundamental analysis from Yahoo Finance data. "
                    "Tickers are read from a watchlist file.")
    parser.add_argument("--file", default="watchlist.xlsx", metavar="FILE",
                        help="Watchlist file (default: watchlist.xlsx). An "
                             ".xlsx file needs 'Category' and 'Ticker' "
                             "columns; a .txt file has one ticker per line "
                             "(# lines ignored) and is treated as a single "
                             "unnamed category")
    parser.add_argument("--quarters", type=int, default=4,
                        help="Number of quarters of history (default 4, "
                             "Yahoo usually provides up to ~5-8)")
    parser.add_argument("--csv", metavar="FILE",
                        help="Save a one-time snapshot comparison to a CSV "
                             "file (overwrites the file each run)")
    parser.add_argument("--journal", metavar="FILE",
                        help="Append today's snapshot as new rows to a "
                             "growing CSV journal (keeps all history)")
    parser.add_argument("--note", default="",
                        help="Optional note stored with journal entries, "
                             "e.g. --note \"bought 2 shares, AI thesis\"")
    parser.add_argument("--html", default="index.html", metavar="FILE",
                        help="HTML report output file (default: "
                             "index.html); summary comparison on top, "
                             "then per-company detail")
    args = parser.parse_args()

    # Read tickers (and categories, for .xlsx) from the watchlist file
    if not os.path.exists(args.file):
        sys.exit(f"Watchlist file '{args.file}' not found. Create an "
                 f".xlsx with 'Category' and 'Ticker' columns, or a .txt "
                 f"file with one ticker per line, e.g.:\n  NVDA\n  AVGO\n  AAPL")
    tickers, category_order, ticker_category = read_watchlist(args.file)
    if not tickers:
        sys.exit(f"'{args.file}' contains no tickers.")

    all_snapshots = {}
    results = []

    for symbol in tickers:
        print(f"Fetching {symbol}...", end=" ", flush=True)
        try:
            name, snapshot, quarterly = analyze_ticker(symbol,
                                                       args.quarters)
        except Exception as exc:
            print(f"FAILED ({exc})")
            continue

        nq = len(quarterly) if quarterly is not None else 0
        extra = ""
        if nq and nq < args.quarters:
            extra = (f" (only {nq}/{args.quarters} quarters available - "
                     f"newly listed or Yahoo history limit)")
        print(f"ok - {name}, {nq} quarters{extra}")

        all_snapshots[symbol] = {m: v for m, v, _ in snapshot}
        results.append((symbol, name, snapshot, quarterly))

    if not results:
        sys.exit("No data fetched for any ticker.")

    if args.csv and all_snapshots:
        pd.DataFrame(all_snapshots).to_csv(args.csv)
        print(f"\nSaved comparison to {args.csv}")

    if args.journal and all_snapshots:
        today = date.today().isoformat()
        rows = []
        for symbol, metrics in all_snapshots.items():
            row = {"Date": today, "Ticker": symbol}
            row.update(metrics)
            row["Note"] = args.note
            rows.append(row)
        journal_df = pd.DataFrame(rows)
        file_exists = os.path.exists(args.journal)
        journal_df.to_csv(args.journal, mode="a", index=False,
                          header=not file_exists)
        print(f"\nAppended {len(rows)} entr"
              f"{'y' if len(rows) == 1 else 'ies'} to {args.journal}")

    if args.html and results:
        html = build_html_report(results, args.quarters, category_order,
                                 ticker_category)
        with open(args.html, "w", encoding="utf-8") as f:
            f.write(html)
        print(f"Report written to {args.html} - open it in a browser.")

    print("Note: educational tool only - not investment advice.")


if __name__ == "__main__":
    main()
