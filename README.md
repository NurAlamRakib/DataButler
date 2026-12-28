# DataButler

**One command to clean messy data and answer questions about it.**

DataButler takes a messy Excel / CSV file - wrong headers, titles on top, mixed date formats, numbers stored as text, currency symbols, `N/A`s, duplicate rows, inconsistent spellings, total rows - and:

1. **Organises it automatically** (no manual steps).
2. Lets you **type a command in plain English** instead of doing Excel work by hand (`total amount by region`, `chart total amount by month`, `top 5 customers by total amount`, `remove duplicates`, ...).
3. Builds **one Excel report**: Summary, Cleaned Data, Working Data, every answer, and **native Excel charts**.
4. Handles **big CSV files** (hundreds of thousands or millions of rows) in chunks with a DuckDB SQL engine, so they do not have to fit in memory.

It is deterministic (rule-based, no guessing), runs fully offline on your own computer, and does not send your data anywhere.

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

Tested with a 320,000-row / 19 MB messy CSV: cleaning + loading took ~5 seconds, each SQL command ~0.01-0.05 seconds. Results match the pandas path exactly.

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

- Drag-and-drop upload (or **Load demo file**).
- Cleaning card with metrics and an expander showing the column profile, fixes and insights.
- Suggestion buttons built from your actual columns.
- Chat box: tables, numbers, charts, summaries; errors are shown inline.
- Sidebar: sheet selector for multi-sheet workbooks and **Download Excel report**.

Only the computer you run it on can reach it (Streamlit default). Nothing is uploaded to a third-party service.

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
examples/
  make_sample.py             generates the two messy demo files
  sample_messy_sales.xlsx    demo workbook (Sales 2024, Customers, Targets)
  sample_messy_orders.csv    demo CSV with title rows, semicolons, BDT amounts
tests/
  test_databutler.py         32 tests: cleaning, parsing, commands, reports, big mode, UI smoke test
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
