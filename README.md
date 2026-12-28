# DataButler

**One command to clean messy data and answer questions about it.**

DataButler takes a messy Excel / CSV file - wrong headers, titles on top, mixed date formats, numbers stored as text, currency symbols, `N/A`s, duplicate rows, inconsistent spellings, total rows - and:

1. **Organises it automatically** (no manual steps).
2. Lets you **type a command in plain English** instead of doing Excel work by hand: `total amount by region`, `chart total amount by month`, `growth of total amount by month`, `forecast total amount for next 3 months`, `join with product_costs.csv on Product ID`, `add column Segment = if Total Amount > 50000 then High else Low`, `remove duplicates`, ...
3. Builds **one Excel report**: Summary, Cleaned Data, Working Data, every answer, and **native Excel charts**.
4. Handles **big CSV files** (hundreds of thousands or millions of rows) in chunks with a DuckDB SQL engine, so they do not have to fit in memory.
5. Runs in the **browser on your computer or phone** (Streamlit) or from the command line.

It is deterministic (rule-based, no guessing). On your own computer it runs fully offline and does not send your data anywhere.

[![Deploy to Streamlit](https://static.streamlit.io/badges/streamlit_badge_black_white.svg)](https://share.streamlit.io/deploy?repository=https://github.com/NurAlamRakib/DataButler&branch=main&mainModule=streamlit_app.py)

---

## Quick start (Windows)

```powershell
cd C:\Users\Asus\OneDrive\Desktop\DataButler
pip install -r requirements.txt
pip install -e .
```

Try it on the included messy demo workbook:

```powershell
# 1) Clean only -> writes examples\sample_messy_sales_cleaned.xlsx
databutler clean examples\sample_messy_sales.xlsx

# 2) One question -> writes examples\sample_messy_sales_report.xlsx
databutler ask examples\sample_messy_sales.xlsx "chart total amount by month"

# 3) Several steps in one line
databutler run examples\sample_messy_sales.xlsx "fill missing in Units with median; add column Net = Total Amount * 0.9; total Net by Region; chart it"

# 4) Type commands one by one (chat mode)
databutler chat examples\sample_messy_sales.xlsx
```

**Recommended for non-technical use - the web app:**

```powershell
databutler ui
```

or simply double-click **`DataButler.bat`** in this folder. It opens a browser page where you drag-and-drop a file, type commands in a chat box, see tables and charts instantly, and click **Download Excel report**.

`dbtr.bat` is a shortcut for the command line (`dbtr clean myfile.xlsx`, `dbtr ask myfile.xlsx "total sales by region"`, ...).

---

## Use it on your phone (free, ~2 minutes, no install)

The web app is a normal Streamlit app, so Streamlit Community Cloud can host it straight from your GitHub repo for free:

1. Open the **[one-click deploy page](https://share.streamlit.io/deploy?repository=https://github.com/NurAlamRakib/DataButler&branch=main&mainModule=streamlit_app.py)** (or go to [share.streamlit.io](https://share.streamlit.io) -> **Create app** -> **Deploy a public app from GitHub**).
2. Sign in with GitHub, pick **Repository** `NurAlamRakib/DataButler`, **Branch** `main`, **Main file path** `streamlit_app.py`, then click **Deploy**.
3. After 2-3 minutes you get a public link such as `https://databutler.streamlit.app` - open it on your phone.
4. In the phone browser menu choose **Add to Home screen** (Chrome) or **Share -> Add to Home Screen** (Safari). It now sits on your home screen like an app; every future `git push` updates it automatically.

Notes for the hosted app:
- Upload the main file **and** any lookup files together in the sidebar uploader, then type e.g. `join with product_costs.csv on Product ID`.
- Files are processed in memory / temp storage of that temporary cloud instance; DataButler does not store your data on any server of its own. (Streamlit Cloud's own privacy terms apply.)
- The app is **public** on the free tier - anyone with the link can open it. Don't upload sensitive data there; use the local version (`DataButler.bat`) for private files.
- Uploaded files can be up to 500 MB; anything over 80 MB (CSV) automatically uses the big-file SQL engine.

---

## What "automatic cleaning" fixes

| Problem in messy files | What DataButler does |
|---|---|
| Title rows, blank rows, merged banner cells above the table | Finds the real header row automatically (works sheet by sheet) |
| Repeated header rows in the middle of data | Removes them |
| Blank trailing "TOTAL" / "Grand Total" rows, footnotes like "Source: ..." | Detects and removes them (reported) |
| Column names with extra spaces, line breaks, weird casing | Cleans them (`"  Order  Date "` -> `Order Date`) and makes duplicates unique |
| Numbers stored as text: `"1,200.50"`, `"৳ 1,200"`, `"1200 BDT"`, `"(500)"`, `"12%"`, `"1.234,56"` | Converts to real numbers (percentages become decimals) |
| Numbers that should stay text: leading-zero ZIPs, phone numbers, 12+ digit codes | Keeps them as text so leading zeros and `+` are not lost |
| Dates in mixed formats: `05/01/2024`, `2024-01-15`, `5 Jan 2024`, `15.01.2024`, native Excel dates | Standardises to real dates. Ambiguous `dd/mm` vs `mm/dd` is resolved from the whole column (day-first by default) |
| `N/A`, `-`, `null`, `#REF!`, blank cells | Treated as missing values (never invented or silently replaced) |
| Category spelling variants: `Dhaka`, `dhaka`, `DHAKA ` | Merged into one consistent spelling |
| `Yes/No`, `TRUE/FALSE`, `Y/N` | Converted to real booleans |
| Exact duplicate rows | Removed (reported) |
| Invalid values inside a numeric/date column (e.g. one `"TBD"` in 1,000 rows) | Left blank and counted; the column still becomes numeric |
| Fully empty rows / columns | Removed |
| Bad values in the middle of an otherwise numeric column (above 2%) | Column stays text and a note is reported - nothing is destroyed |

After cleaning you get a **column profile** (type, non-empty, missing, unique, min/median/mean/max, outliers, top values), a **change log**, and **automatic insights**.

---

## What you can type

Type commands the way you would ask a colleague. Case, punctuation, "please", "show me", "what is ..." do not matter.

### Ask questions

| You type | You get |
|---|---|
| `summary` | Overview, column types, auto insights |
| `show columns` | Column list with detected types |
| `show 3 rows` / `first 10 rows` / `head 5` | Preview rows |
| `total amount by region` | Sum per group (tables sorted big -> small) |
| `average unit price by product` | Mean per group (`median`, `max`, `min`, `count`, `std` also work) |
| `total amount where region = Dhaka and product = Widget A` | Filter + answer (any command can have `where ...`) |
| `total amount where order_date >= 2025-01-01` | Date filters with `>`, `>=`, `<`, `<=`, `=`, `between` not needed - just combine conditions |
| `total amount by month` | Date grouping: `year`, `quarter`, `month`, `week`, `weekday`, `day`; or `by Order Date month` |
| `top 5 customers by total amount` | Top / bottom N groups (`bottom 5 products by units`) |
| `which region has the highest total amount` | The winning group (also `lowest`, `most`, `least`) |
| `total amount by region and product` | Multi-column grouping |
| `how many rows` | Row count |
| `pivot total amount by region and product` | Cross-tab |

### Time intelligence & statistics (one command each)

| You type | You get |
|---|---|
| `growth of total amount by month` | Month-over-month growth % (`Previous` + `Growth (%)` columns) |
| `growth of total amount by month yoy` / `yoy growth of total amount by month` | Year-over-year growth % (same period last year) |
| `monthly growth of total amount` | Same as growth by month, natural phrasing (`quarterly`, `yearly`, `weekly`, `daily` work too) |
| `chart growth of total amount by month` | Line chart of the growth % |
| `running total of total amount by month` | Cumulative total over time (`Running Total` column) |
| `share of total amount by region` | Each group's share of the total (`Share (%)` column, sums to ~100%) |
| `share of total amount by region and product` | Share within each combination of groups |
| `correlation units and total amount` | Pearson correlation + plain-English strength (`n = ...`) |
| `correlation between units and total amount where region = Dhaka` | Correlation on filtered rows |
| `forecast total amount by month for next 3 months` | Linear-trend forecast: historical `Actual`, fitted line + future `Forecast` rows (default 3 periods; up to 60) |
| `forecast total amount for next 6 months` | Uses the first date column and monthly periods |
| `forecast total amount by quarter for next 4 quarters` | Quarterly forecast (`2025-Q1`, ...) |
| `chart forecast total amount by month for next 3 months` | Line chart with `Actual` and `Forecast` series |

Growth is calendar-correct: with missing periods the growth stays blank instead of comparing the wrong months. Any of these can take a `where ...` filter.

### Look up / join another file or sheet (XLOOKUP style)

| You type | You get |
|---|---|
| `join with product_costs.xlsx on Product ID` | Left join: adds every column from the other table whose key matches |
| `join with prices.csv on Product ID` | Same for CSV/TSV/JSON/Parquet files |
| `join with data.xlsx sheet Products on Product ID` | Choose a specific sheet of the other workbook |
| `join with Targets on REGION` | Join another sheet of the **same** workbook (name without extension) |
| `lookup Category, Unit Cost from product_costs.csv by Product ID` | Adds only the columns you name |
| `inner join with prices.csv on Product ID` | Keeps only matching rows (`outer join with ...` also works) |

Details: the lookup file is auto-cleaned first (headers, types, spellings) and can sit next to your data file, in the current folder, or be given as a full path; file extensions like `.xlsx`/`.csv` are optional. Keys are matched smartly: numeric-to-numeric as numbers, otherwise as trimmed case-insensitive text (so `REGION` matches `Region`, and `Widget A` matches ` widget a `). If the lookup table has duplicate keys the first one is used (like VLOOKUP). Columns that already exist are skipped and reported; unmatched rows get blanks.

### Charts (saved as native Excel charts + shown on screen)

| You type | Chart type |
|---|---|
| `chart total amount by region` | Column chart (auto: pie when there are <= 6 groups) |
| `chart bar of total amount by region` | Vertical bars |
| `plot line of total amount by month` | Line chart |
| `pie chart of total amount by payment status` | Pie (top slices + "Other") |
| `chart area of total amount by month` | Area |
| `histogram of total amount` | Distribution |
| `scatter total amount vs units` | Scatter |
| `chart it` | Charts the previous result |

### Organise / fix (changes the working table)

| You type | Effect |
|---|---|
| `remove duplicates` / `remove duplicates on customer id` | Drops duplicate rows |
| `fill missing in Units with median` | Fill with `mean`, `median`, `mode`, `0`, a number, or a value like `Unknown` |
| `fill missing` | Fills each column automatically (median for numbers, mode otherwise) |
| `drop rows with missing values` / `drop rows with missing values in Region` | Removes incomplete rows |
| `drop columns Notes, Payment Status` / `keep columns Region, amount` | Column selection |
| `rename REGION to Region` | Rename |
| `replace Refund with Returned in Payment Status` | Find and replace (leave out the column to search all text columns) |
| `split Name by space into First, Last` | Split one column into several |
| `merge First and Last into Full Name with space` | Join columns |
| `add column Net = Total Amount * 0.9` | New calculated column (`+ - * /`, column or number on each side) |
| `add column Segment = if Total Amount > 50000 then High else Low` | IF / bucket column (any condition: `and`, `or`-free conditions, `contains`, dates; numeric or text results; `else` optional) |
| `add column Days = days between Order Date and Delivery Date` | Date difference in days (later minus earlier) |
| `add column Share = percentage of Total Amount by Region` | Each row's share of its group's total, in % |
| `add column Cum = running total of Total Amount by Order Date` | Cumulative total in date order |
| `add column Rounded = round Total Amount to 0` | Rounded copy of a column |
| `add column Sales Rank = rank by Total Amount` | Rank column (highest = 1, ties share the same rank) |
| `rank by Total Amount` / `rank by Total Amount asc` | Adds a `Rank` column (descending / ascending) |
| `round Total Amount to 2` | Rounds a column in place |
| `convert order_date to date` | Force type: `number`, `date`, `text`, `boolean` |
| `sort by Net desc` | Sort the working table |
| `filter region = Dhaka and payment status = Paid` | Keep only matching rows |
| `undo` | Undo the last change (up to 12 steps) |

Filters support `=`, `!=`, `>`, `>=`, `<`, `<=`, `contains`, `not contains`, `starts with`, `ends with`, `in`, `not in`, `is empty`, `is not empty`, combined with `and`.

### Save / export

| You type | Effect |
|---|---|
| `save` / `save as result.xlsx` | Full report workbook |
| `export to clean_data.csv` | Current working table as CSV |
| `clear results` | Forget previous answers (data stays) |
| `help` | Cheat sheet |

Multiple steps can be chained with `;`, e.g.

```
fill missing in Units with median; add column Net = Total Amount * 0.9; total Net by Region; chart it; save as result.xlsx
```

A full analyst workflow on the demo workbook in **one line**:

```
join with sample_product_costs.csv on Product; add column Cost = Units * Unit Cost (BDT); add column Profit = Total Amount - Cost; add column Segment = if Total Amount > 50000 then High else Low; fill missing in Units with median; total Profit by Segment; chart it; growth of Total Amount by month; forecast Total Amount by month for next 3 months; save as result.xlsx
```

Useful column-name matching: `sales` finds `Sales` or `Total Sales (USD)`, `regions` finds `Region`, `order` finds `Order Date` if it is the only match. If a name is ambiguous, DataButler lists the candidates instead of guessing.

---

## The Excel report

Every `ask` / `run` / `clean` / `save` writes a workbook like this:

| Sheet | Content |
|---|---|
| **Summary** | Cleanup summary, answers & results, live column profile, auto insights, change log, other sheets, command log |
| **Cleaned Data** | The active sheet after automatic cleaning |
| **Clean - &lt;sheet&gt;** | Every other sheet of the workbook, cleaned |
| **Working Data** | The table after your organising commands (only when you changed it) |
| one sheet per result | The result table + its native Excel chart, next to the data |
| **Export** | `save` also mentions full CSV files for big data, and `export to x.csv` writes just the working table |

Charts are real Excel charts (not pictures), so you can edit them in Excel. Data sheets are frozen at the header with an auto-filter, readable column widths and proper number/date formats.

---

## Big files

- **Excel** files are limited by Excel itself to 1,048,576 rows per sheet. DataButler handles all of them; if a table is larger than one sheet can show, the report contains a preview and points you to a CSV export.
- **CSV** files larger than **80 MB** automatically switch to **big-file mode**:
  - cleaned in chunks (250,000 rows at a time) so memory stays low,
  - the full cleaned data is written to `<name>_cleaned.csv` next to the report,
  - all commands are answered by SQL on **DuckDB** (instantly, on millions of rows),
  - `save` also writes the full working table to `<report>_data.csv`,
  - the Excel report shows the first 50,000 rows per sheet as a preview, plus the Summary and every answer/chart.
- Change the threshold with the environment variable `DATABUTLER_BIG_MB` (default `80`):

  ```powershell
  $env:DATABUTLER_BIG_MB = "20"
  databutler ask huge_orders.csv "total amount by region"
  ```

Tested with a 320,000-row / 19 MB messy CSV: cleaning + loading took ~5 seconds, each SQL command ~0.01-0.05 seconds. Joins, `if` columns, shares, running totals, ranks, rounding, growth, correlation and forecasts all work in big-file mode too; the tests compare every one of them against the pandas engine on the same file.
  - In the web app (including the hosted phone version) you can join files you uploaded together - they live in the same temporary folder on the server.

---

## Supported files

`.xlsx`, `.xlsm`, `.xls`, `.csv`, `.tsv`, `.txt` (delimited), `.json`, `.jsonl`, `.parquet`. Multi-sheet Excel workbooks are cleaned sheet by sheet; the sheet with the most data is analysed by default (choose another with `--sheet "Customers"` or in the web app).

---

## Command line reference

```
databutler clean <file> [-o out.xlsx] [--fill keep|auto|median|mean|mode|zero|drop]
databutler ask   <file> "<command>" [-o report.xlsx] [-q] [--rows 15]
databutler run   <file> "<step1>; <step2>; ..." [-o report.xlsx]
databutler chat  <file> [-o report.xlsx]        # interactive: type commands, 'quit' saves the report
databutler ui   [--port 8501]                   # web app
databutler commands                             # print the cheat sheet
```

Common options: `--sheet NAME` (analyse one sheet), `--fill HOW` (fill missing values during cleaning), `-o PATH` (output workbook). `databutler` is also available as `python -m databutler ...` and via `dbtr.bat`.

Exit code is `0` on success and `1` on error; errors are short plain-English messages.

---

## Web app

`databutler ui` (or `DataButler.bat`) starts Streamlit locally on `http://localhost:8501`:

- Drag-and-drop upload of one or several files (or **Load demo file**). Upload related files together and you can `join with other.csv on ID`.
- Cleaning card with metrics and an expander showing the column profile, fixes and insights.
- Suggestion buttons built from your actual columns (summary, totals, chart, growth, top 5, ...).
- Chat box: tables, numbers, charts, summaries, joins and column commands; errors are shown inline.
- Sidebar: sheet selector for multi-sheet workbooks, names of the other files available to join, and **Download Excel report**.
- Phone-friendly layout (columns wrap on narrow screens); deploy it online for phone use with the steps above.

When you run it locally, only your computer can reach it (Streamlit default). Nothing is uploaded to a third-party service.

---

## How it is built

```
databutler/
  ingest.py    forgiving readers: header-row detection, merged cells, CSV sniffing, JSON/Parquet
  clean.py     automatic cleaning pipeline + fill-missing strategies + profiling
  analyze.py   column resolution, filters, group-by, date grouping, pivot, histogram, charts
  commands.py  plain-English command parser + DataSession (pandas executor, undo, save)
  bigdata.py   chunked CSV cleaning + DuckDB SQL engine for big files
  report.py    XlsxWriter report: Summary, data sheets, result sheets, native Excel charts
  cli.py       clean / ask / run / chat / ui / commands
  ui.py        Streamlit web app
streamlit_app.py             entry point for Streamlit Community Cloud (phone/online use)
.streamlit/config.toml       Streamlit theme & upload-limit config
.github/workflows/tests.yml  CI: runs the test suite on every push
examples/
  make_sample.py             generates the messy demo files
  sample_messy_sales.xlsx    demo workbook (Sales 2024, Customers, Targets)
  sample_messy_orders.csv    demo CSV with title rows, semicolons, BDT amounts
  sample_product_costs.csv   lookup table for the join / lookup demo commands
tests/
  test_databutler.py         39 tests: cleaning, parsing, commands, joins, computed columns,
                             growth/forecast/correlation, reports, big mode, UI smoke test
```

Run the tests:

```powershell
python -m pytest -q
```

The demo workbook is deliberately nasty: merged title banner, a subtitle row, a blank row, padded header names, 124 mixed-format dates (native Excel dates, `dd/mm/yyyy`, ISO, `05 Jan 2024`, `5.1.2024`), currency strings with `৳` and BDT, accounting negatives `(625.00)`, `N/A` values, 6 exact duplicates, a repeated header row, a `TOTAL` row, a footnote, and region/product/payment spellings in 2-4 variants. `databutler clean examples\sample_messy_sales.xlsx` turns it into a clean 118-row table in one command.

---

## Honest limitations

- **Not an LLM.** Commands are parsed by a rule-based engine built for data tasks. It covers a wide range of natural phrasings (see `help`), but a completely free-form question outside those patterns gets a clear error and the list of supported examples instead of a guess. An optional LLM "translator" could sit in front of the same command engine later.
- Ambiguous numeric dates (e.g. `01/05/2024` with no day > 12 anywhere in the column) are read **day-first** (BD/UK convention). Use `convert ... to date` or fix the source if your file is month-first.
- Only **case/whitespace** spelling variants are merged automatically. Typos or different names (`Chittagong` vs `Chattogram`) are left alone - use `replace ... with ... in ...`.
- **Joins** are left joins by default; they match one key set with the same column names on both sides (case/spacing tolerant) and use the first match when the lookup table has duplicate keys. Use `lookup Col from <file> by <key>` when you want only specific columns.
- **`if` columns** handle one condition (`<col> <op> <value>` with optional `and ...`); for nested business rules chain two `if` columns.
- **Forecast** is a straight linear trend (least squares) on period totals - great for a quick baseline, not a seasonal/ARIMA model. **Correlation** is Pearson (linear) on rows where both columns have values. **Growth** compares calendar periods (so missing months stay blank) and needs at least two periods.
- In **big-file mode**, `rename`, conditional columns, shares, running totals, ranks and joins all run as SQL views over the cleaned data, and the new result commands reuse the same pandas post-processing so both engines return the same numbers (covered by tests).
- Multi-row grouped headers are flattened to a single header row; wide pivot-style sheets with merged group headers may need `rename`.
- If more than 2% of a column's values are non-numeric text, the column stays text (so real categories are not damaged). `convert <col> to number` forces it.
- `.xls` (legacy) files are read without merged-cell filling; re-save as `.xlsx` for best results.
- In big-file mode, column profile statistics/outliers come from the first 50,000 cleaned rows (aggregates and counts are always exact over the full data). `rename`/`add column` etc. create SQL views over the cleaned table - the CSV exports contain the complete final data.
- Excel itself cannot store more than 1,048,576 rows or show more than ~32k characters in one cell; the report truncates those safely and points to CSV.

---

## Ideas for the next version

- Natural-language front-end via an LLM that translates free-form questions into the existing command steps (the deterministic engine stays the source of truth).
- Fuzzy duplicate detection for categories and near-duplicate rows.
- Native charts for pivot results and multi-column `group by` combinations.
- One-file Windows `.exe` packaging (PyInstaller).
- Scheduled "drop a file in this folder and get a report" automation.
