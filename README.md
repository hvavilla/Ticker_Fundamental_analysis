# Fundamental Analysis Tool

A Python script that pulls the latest data from Yahoo Finance for any list of
stock tickers and produces fundamental-analysis tables with an automatic
interpretation column — based on the ratio toolkit from our learning sessions.

**Educational tool only. Not investment advice.**

---

## What it produces

For each ticker you pass in:

1. **Fundamental snapshot** — 17 metrics with an Assessment column:

   | Category | Metrics |
   |---|---|
   | Valuation | P/E (trailing & forward), PEG, P/S, P/B, EV/EBITDA |
   | Profitability | Gross margin, Net margin, ROE |
   | Financial health | Debt/Equity, Current ratio |
   | Cash | Free cash flow, FCF-vs-earnings honesty check |
   | Growth & payout | Revenue growth (YoY), Dividend payout |

   The Assessment column applies rules of thumb automatically, e.g.
   `PEG 0.31 → "growth looks cheap"` or
   `ROE 95% → "exceptional - check buyback inflation"`.

2. **Income statement staircase** — quarter-by-quarter:
   Revenue → Gross profit → Operating profit → Net income,
   plus net margin and quarter-over-quarter revenue growth.

3. **Side-by-side comparison** — when you pass multiple tickers.

4. Optional **CSV snapshot** or **CSV journal** (see below).

---

## Installation

Requires Python 3.9+.

```bash
pip install yfinance pandas tabulate
```

(`tabulate` is optional — without it the tables print in a plainer format.)

The script needs an internet connection at run time: it fetches everything
live from Yahoo Finance and stores nothing by default.

---

## Usage

```
python fundamental_analysis.py [options]
```

Tickers are read from a `watchlist.txt` file in the same folder (one ticker per line, `#` lines
ignored). The script prints only short status lines to the terminal; the
full analysis goes into the HTML report (written by default to
`index.html`).

| Option | Meaning | Default |
|---|---|---|
| `--file FILE` | Text file with one ticker per line | watchlist.txt |
| `--quarters N` | Quarters of income-statement history to display | 4 |
| `--csv FILE` | Save a one-time snapshot comparison (overwrites FILE) | off |
| `--journal FILE` | Append today's snapshot to a growing history file | off |
| `--note "TEXT"` | Note stored with journal entries | empty |
| `--html FILE` | HTML report output file (summary comparison on top, then per-company detail) | index.html |

---

## Examples

### 1. Analyze a single stock

```bash
python fundamental_analysis.py
```

Prints NVIDIA's snapshot table and its last 4 quarters.

### 2. Compare several stocks

```bash
python fundamental_analysis.py
```

Prints each company's tables, then a side-by-side comparison of all three —
useful for the "always compare against peers" habit.

### 3. More quarterly history

```bash
python fundamental_analysis.py --quarters 8
```

Note: Yahoo's free data usually provides only ~5–8 quarters. For deeper
history (e.g. 12 quarters), use sources built on SEC filings such as
stockanalysis.com, macrotrends.net, or the SEC EDGAR API.

### 4. One-time snapshot to open in Excel

```bash
python fundamental_analysis.py --csv today.csv
```

Creates `today.csv` with the comparison table. Running again with the same
filename **overwrites** it — this mode is a photograph of one moment.

### 5. Build a decision journal over time

```bash
python fundamental_analysis.py --journal journal.csv --note "monthly check"
```

Appends one dated row per ticker to `journal.csv`, keeping all previous
rows. Run it monthly and the file becomes a history of how each ratio
evolved — open it in Excel/Google Sheets and chart P/E or PEG over time.

Example journal after three monthly runs:

```
Date,Ticker,Price,...,P/E (trailing),PEG,Net margin,...,Note
2026-07-28,NVDA,$190,...,31.20,0.31,52.0%,...,monthly check
2026-08-28,NVDA,$205,...,33.50,0.38,51.8%,...,monthly check
2026-09-28,NVDA,$188,...,29.80,0.41,51.2%,...,bought 2 shares
```

### 6. Journal with a trade note

```bash
python fundamental_analysis.py --journal journal.csv --note "bought 2 shares - AI capex thesis intact"
```

Recording *why* you acted, next to the numbers on that day, is the core of
a decision journal: months later you can check whether your reasons broke
or just the price did.

### 7. HTML report to view in a browser

```bash
python fundamental_analysis.py --html report_2026-07-30.html
```

Writes `index.html` by default — open it in any browser. Layout: the
**side-by-side summary comparison sits at the top**, followed by each
company's full snapshot and quarterly staircase. Assessments appear as
color-coded badges (green = favorable, amber = caution, red = warning).
Handy for printing or sharing; combine with other options freely, e.g.
`--html index.html --journal journal.csv`.

## Automated monthly report + GitHub Pages

A GitHub Actions workflow (`.github/workflows/monthly-report.yml`) runs on
the 1st of every month, regenerates `index.html` from the current
`watchlist.txt`, and commits it back to `main` if it changed. GitHub Pages
serves that file at:

`https://hvavilla.github.io/Ticker_Fundamental_analysis/`

---

## CSV mode vs journal mode

| | `--csv` | `--journal` |
|---|---|---|
| Behavior | Overwrites the file | Appends rows, keeps history |
| Contains | Latest run only | Every run, dated |
| Analogy | A photograph | A diary |
| Use for | Comparing stocks today | Tracking ratios over months |

`--quarters` does not affect either file — it only controls the on-screen
staircase table. The journal records the snapshot ratios as seen on each
run date, which is history Yahoo cannot give you.

---

## Reading the output — quick reminders

- **Trailing vs forward P/E**: past 12 months vs analyst estimates. A big
  gap (e.g. AVGO ~67 vs ~26) means large expected earnings growth — or an
  accounting distortion such as acquisition amortization.
- **FCF vs earnings** near 1.0 = cash tracks reported profit ("honest
  earnings"). A big gap deserves investigation before judging the P/E.
- **Very high ROE** (>40%) can be inflated by buybacks shrinking the
  equity base (e.g. Apple). Check ROIC for the ungameable version.
- **P/B** is meaningful for banks and asset-heavy firms, mostly noise for
  IP-driven tech.
- **Seasonal businesses** (like Apple's December quarter): compare
  year-over-year, never quarter-to-quarter.
- Ratios always need context: compare against the company's own history
  and its industry peers, not just the overall market.

---

## Troubleshooting

| Problem | Likely cause / fix |
|---|---|
| `yfinance is not installed` | `pip install yfinance` |
| A metric shows `-` | Yahoo doesn't provide that field for this ticker |
| `failed to fetch data` | Check ticker spelling, internet connection; Yahoo occasionally rate-limits — wait a minute and retry |
| Fewer quarters than requested | Yahoo's free history limit (~5–8 quarters) |
| Wrong/odd numbers | Yahoo data can lag or contain errors right after earnings; cross-check important numbers against the company's investor-relations page |

---

## Ideas for future versions

- SEC EDGAR data source for unlimited quarterly history
- Peer-group averages column (auto-compare vs sector)
- Technical indicators (RSI, moving averages, MACD) — next on the
  learning list
- Chart the journal file automatically
