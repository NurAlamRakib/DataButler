# DataButler

**One command to clean messy data and answer questions about it.**

DataButler takes a messy Excel / CSV file - wrong headers, titles on top, mixed date formats, numbers stored as text, currency symbols, `N/A`s, duplicate rows, inconsistent spellings, total rows - and:

1. **Organises it automatically** (no manual steps).
2. Lets you **type a command in plain English** instead of doing Excel work by hand: `total amount by region`, `chart total amount by month`, `growth of total amount by month`, `forecast total amount for next 3 months`, `join with product_costs.csv on Product ID`, `add column Segment = if Total Amount > 50000 then High else Low`, `remove duplicates`, ...
3. Builds **one Excel report**: Summary, Cleaned Data, Working Data, every answer, and **native Excel charts**.
4. Handles **big CSV files** (hundreds of thousands or millions of rows) in chunks with a DuckDB SQL engine, so they do not have to fit in memory.
5. Runs in the **browser on your computer or phone** (Streamlit), from the command line, or as a **standalone `DataButler.exe`** (no Python needed).
6. Optionally attaches an **LLM front-end**: ask a completely free-form question, the LLM translates it into regular commands, and the deterministic engine validates and executes them.
7. **Fuzzy review**: suggests near-duplicate category spellings (`Dhaaka` -> `Dhaka`) and near-duplicate rows, and merges/removes them only when you ask.
8. **Drop-a-file automation**: point `databutler watch` at a folder (or schedule it with Task Scheduler) and every Excel/CSV dropped in becomes an automatic report with default charts.
9. **Point & click + universal icons (every feature in dropdowns)**: if you are not sure what to type, pick a category and an action, choose your columns from lists and press Run - DataButler writes and runs the command. It covers looking at data, totals/averages, pivots, charts, sorting/top, filters, growth/forecast, **Excel-style math columns (add / subtract / multiply / divide)**, cleaning, columns/text and joins. Every task has an icon, and copying a whole help line (command + explanation) also works.

It is deterministic (rule-based, no guessing). Without the optional AI assist it runs fully offline and never sends your data anywhere; with AI assist, only the column schema and your question go to the LLM you configure (the data rows stay on your machine).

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

or simply double-click **`DataButler.bat`** in this folder. It opens a browser page where you drag-and-drop a file, click the suggested one-click buttons or use the **🧭 Point & click — no typing needed (every feature)** panel (choose a category → action → columns; the command is written for you, including **Excel-style math** like multiply/add/subtract/divide), type commands in the chat box, see tables and charts instantly, and click **Download Excel report**.

`dbtr.bat` is a shortcut for the command line (`dbtr clean myfile.xlsx`, `dbtr ask myfile.xlsx "total sales by region"`, ...).

**Other entry points:** `databutler watch` (drop files in a folder → reports), `scripts\build_exe.py` (standalone `DataButler.exe`), and `--ai` on ask/run/chat (free-form questions via a configured LLM). Details below.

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
| Timezone-aware timestamps: `2026-12-06 13:12:40+00:00`, `2026-12-09T10:00:00Z`, `+05:00` offsets | Converted to UTC and stored as plain Excel date/time values (Excel has no timezones) - never crashes on CSV exports from databases/APIs |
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
| `total amount where year = 2024 and month name = Jan` | Filter on date parts: `year`, `quarter`, `month`, `week`, `weekday`, `day`, `month name` (e.g. `year = 2024`, `month = 2024-03`, `weekday = Mon`); works in big-file mode too |
| `total amount by month` | Date grouping: `year`, `quarter`, `month`, `week`, `weekday`, `day`; or `by Order Date month` |
| `top 5 customers by total amount` | Top / bottom N groups (`bottom 5 products by units`) |
| `which region has the highest total amount` | The winning group (also `lowest`, `most`, `least`) |
| `total amount by region and product` | Multi-column grouping |
| `how many rows` | Row count (small typos like `how many recods` are understood too) |
| `how many columns` | Column count (`column count`, `number of columns`, `how many columns are there`, typos like `how many culm have?` all work) |
| `sum of all columns` | Table with the total of every numeric column + the grand total. Typos like `sum of all colum` / `coulm` and `total of each column` / `column totals` work too |
| `sum of all rows` / `sum of raw` | One overall grand total of all numbers in the table (`total of everything`, `sum of all numbers` work too) |
| `sum of best sell` / `best selling product` / `which product sells best` | Best seller: top product / category by total (auto-detects product-like group and main amount column; add `by units` to rank by another column) |
| `pivot total amount by region and product` | Cross-tab (`chart pivot ...` or `chart it` turns it into a native multi-series chart) |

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
| `chart total amount by region and product` | **Grouped bars**: one row per region, one series per product |
| `chart pivot total amount by region and product` | **Pivot chart**: every pivot column becomes its own series |
| `chart total amount and units by region` | **Multi-series** chart (one series per value column) |
| `chart it` | Charts the previous result; understands pivots, multi-column group-bys and uses the right series for growth / forecast / share results |

Chart behaviour: several numeric series are never squeezed into an automatic pie chart - auto mode uses grouped columns (or lines over time); asking for `pie chart` with several series gives a clear error instead of a misleading picture. Multi-column group-by results are reshaped into a wide table for the chart (e.g. Region x Product -> one series per product). All of these are native Excel charts in the report.

Natural requests also work: `make a chart of total amount by region`, `make a bar chart of ...`, `show me a line chart of ...`, `visualize total amount by month`. Friendly messages like `hi`, `hello!` or `thanks` get a helpful reply instead of an error; `show me first 5 rows` works too.

### Excel-style math columns (no formula needed)

| You type | Effect |
|---|---|
| `multiply Units by Unit Price as Revenue` | New column `Revenue = Units × Unit Price` (`as <name>` is optional; a sensible name is generated) |
| `Units * 2 as DoubleUnits` | Column × number; symbols `+ - * / × ÷ −` all work |
| `add Units and Total Amount as Sum1` / `add 100 to Total Amount as Bigger` | Add two columns or a number to a column |
| `subtract Cost from Sales as Profit` / `Total Amount - Units` | Subtract in the right order (`subtract X from Y` = Y − X) |
| `divide Total Amount by Units as Ratio` / `Total Amount / Units` | Divide; division by zero becomes blank instead of crashing |
| `add column Net = Total Amount * 0.9` | Classic `add column` syntax still works |
| `add column Flag = if Sales > 50000 then High else Low` | IF / bucket column |

Every operation is also in the dropdown: **🧮 Math column (like Excel)** → choose operation → pick two columns or type numbers → name the new column → **▶ Run**.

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
| `sort by Net desc` / `arrange it by date` | Sort the working table. `arrange`/`organize`/`order`/`sort` all work; `by date` picks your date column (oldest first); say `newest first`, `descending`, `reverse`, `oldest first` etc. for direction |
| `filter region = Dhaka and payment status = Paid` | Keep only matching rows |
| `undo` | Undo the last change (up to 12 steps) |

Filters support `=`, `!=`, `>`, `>=`, `<`, `<=`, `contains`, `not contains`, `starts with`, `ends with`, `in`, `not in`, `is empty`, `is not empty`, combined with `and`. The left side can also be a date part: `year = 2024`, `month = 2024-03`, `month of Order Date = 2024-03`, `quarter = 2024-Q1`, `weekday = Mon`, `month name = Jan`, `week = 2024-W01`, `day = 2024-03-15`.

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

## Fuzzy matching: near-duplicate values & rows

Clean data often still hides *almost* duplicates that exact matching cannot see: typos in a city or product name, or two rows that describe the same sale with one field changed. DataButler can **suggest** these - and only changes data when you explicitly ask.

| You type | You get |
|---|---|
| `find fuzzy values` | Table of suggested merges: Column, Value, Rows, Suggested, Similarity (%) |
| `find fuzzy values in City, Region at 90%` | Only those columns, with a custom similarity threshold (default 85%) |
| `merge fuzzy values` / `merge fuzzy values in City` | Applies the suggested merges (variant -> most common spelling) |
| `find near duplicates` | Row pairs that agree on most columns: Row A, Row B, Match (%), Differs in |
| `find near duplicates at 90%` | Same with a custom threshold (default 80%) |
| `remove near duplicates` | Drops them, keeping the most complete row of each group (ties -> earliest) |
| `databutler clean file.xlsx --fuzzy` | Also merges near-duplicate category spellings during cleaning |

How it decides:
- **Values**: case, punctuation and spacing are ignored; word order does not matter (`Plan Premium` == `Premium Plan`); small typos are caught with a similarity ratio on the compact letters (`Dhaaka` -> `Dhaka`, 90.9%; `Sylhett` -> `Sylhet`, 92.3%). Values that differ in their **digits are never merged** (`Zone 1` vs `Zone 2`, IDs, years are safe). Values shorter than 4 letters are left alone. The most frequent spelling wins.
- **Rows**: the first 1,500 data rows are compared pairwise; two rows are "near duplicates" when at least half of their columns are filled in both rows and they agree on at least 80% of those comparable columns. `Differs in` tells you exactly which cells disagree. Removing keeps the row with the most filled cells.
- **Advisory by default**: `find ...` never changes anything; `merge ...` / `remove ...` snapshot first, so `undo` restores the table.
- **Big-file mode**: fuzzy value suggestions and merges work through SQL (`CASE WHEN` rewrite) for text columns with up to 1,500 distinct values; pairwise near-duplicate row detection is not available for millions of rows and says so clearly.

---

## AI assist (optional LLM front-end)

The built-in parser understands a wide range of phrasings, but if you want to ask **anything** - e.g. *"which region brings in the most money and how does it trend through the year?"* - connect an LLM. It only **translates**; the deterministic engine still validates every command with the normal parser and executes it, so the numbers and charts are exactly the same as if you had typed the commands yourself.

```powershell
# cloud (OpenAI, Gemini, Groq, OpenRouter, Mistral - any OpenAI-compatible endpoint)
$env:DATABUTLER_LLM_API_KEY = "your-key"
databutler ask examples\sample_messy_sales.xlsx "which region brings in the most money?" --ai

# local & private with Ollama - no key, nothing leaves the computer
ollama pull llama3.1
$env:DATABUTLER_LLM_BASE_URL = "http://localhost:11434/v1"
databutler chat examples\sample_messy_sales.xlsx --ai
```

```
> which region brings in the most money?
AI translated your question into: total Total Amount by REGION; chart it  (Totals by region with a chart.)
[table + chart ...]
```

| Variable | Meaning |
|---|---|
| `DATABUTLER_LLM_API_KEY` | Key for an OpenAI-compatible API. Fallbacks: `OPENAI_API_KEY`, `GEMINI_API_KEY` / `GOOGLE_API_KEY`, `GROQ_API_KEY`, `OPENROUTER_API_KEY`, `MISTRAL_API_KEY` |
| `DATABUTLER_LLM_MODEL` | Model name. Defaults: `gpt-4o-mini` (OpenAI), `gemini-2.0-flash` (Gemini), `llama-3.3-70b-versatile` (Groq), `openai/gpt-4o-mini` (OpenRouter), `mistral-small-latest` (Mistral), `llama3.1` (local) |
| `DATABUTLER_LLM_BASE_URL` | OpenAI-compatible endpoint; required for local models (no key needed for `localhost` / `127.0.0.1`) |
| `DATABUTLER_AI` | Set to `1` to enable the AI fallback without passing `--ai` every time |

How a question is handled:
1. The deterministic parser runs first. If it understands the text, no LLM is called at all.
2. Otherwise (with `--ai`, `DATABUTLER_AI=1`, or the sidebar toggle in the web app) the LLM receives **only the column schema + your question** (not the data rows) and must answer with JSON: `{"commands": [...], "explanation": "..."}`.
3. Every proposed command is validated with `parse_command`. If one fails, the model gets one repair round with the exact parser error. Anything still invalid is rejected - it is never executed blindly.
4. The validated commands run through `session.execute`, so they show up in the report, command log, charts and `undo` history like any other command. The translated plan is always printed/shown (`AI translated your question into: ...`) so you can see what was understood.
5. Without AI configured, `--ai` gives a clear message telling you which variable to set; without `--ai` the normal parser error is shown. The web app shows an "AI assist (optional LLM)" panel with a toggle when a model is configured.

Works for normal files and big-file mode (the schema comes from the preview sample). The LLM sees only column names, types and a few example values - see "Honest limitations".

---

## Folder watcher: drop a file, get a report

`databutler watch` turns a folder into an automatic reporting inbox. Drop an Excel/CSV file into it and DataButler cleans it, runs a few sensible default analyses (totals by category with a chart, monthly trend, top 5, growth - up to 4) and writes a complete Excel report.

```powershell
databutler watch                              # watches .\DataButler_Inbox every 60 s (Ctrl+C to stop)
databutler watch "D:\Dropbox\Inbox" --every 30
databutler watch --once                       # single pass and exit (for Task Scheduler / cron)
databutler watch --out "D:\Reports" --archive "D:\Done" --keep --no-auto-charts
```

- **Inbox layout** (created automatically, e.g. `DataButler_Inbox\`):
  - `_reports\<name>_report.xlsx` - the Excel report for each file
  - `_processed\<name>` - input files that were processed (moved here so they are not reported twice)
  - `_failed\<name>` + `_failed\<name>_ERROR.txt` - unreadable/corrupt/non-data files, with the reason
  - subfolders, hidden/temp files (`~$...`), unsupported types and the watcher's own outputs are ignored
- **Easy scheduling on Windows** (in `scripts\`):
  - `watch_folder.bat` - double-click to keep watching (keep the window open)
  - `setup_watch_task.bat` - creates the Task Scheduler job **DataButlerWatch** that runs `watch_once.bat` every 5 minutes (works while you are logged in; no admin prompt usually needed)
  - `remove_watch_task.bat` - removes that job
  - `watch_once.bat` - one pass with output appended to `DataButler_Inbox\watch.log`; it uses `dist\DataButler.exe` automatically if the exe has been built
- **Big files** work too: reports show a preview plus the full cleaned CSV in the reports folder.
- One bad file never stops the watcher - it is moved to `_failed` with an error log and the loop continues.

---

## Standalone Windows .exe (no Python needed)

You can build a single-file `DataButler.exe` with PyInstaller:

```powershell
pip install pyinstaller
python scripts\build_exe.py        # -> dist\DataButler.exe  (~330 MB, one file)
```

The GitHub Actions workflow `build-exe.yml` also builds it on Windows for every version tag and attaches it to the GitHub **Releases** page, so you can simply download `DataButler.exe`.

- **Included:** everything in the command line - `clean`, `ask`, `run`, `chat`, `watch`, `commands`, `--ai`, fuzzy matching, multi-series charts, the whole big-file DuckDB engine and Excel report writer.
- **Not included (on purpose, to keep the file smaller):** the Streamlit web app (`ui`), matplotlib and PyInstaller's pyarrow support - `.parquet` input and `databutler ui` need the normal Python install. Fuzzy values and report charts do not need pyarrow.
- Because it is a one-file build, the first launch takes roughly 10-20 seconds while it unpacks itself to a temp folder; every run starts a fresh process.
- Example: `DataButler.exe ask my_sales.xlsx "total amount by region" -o report.xlsx` or just `DataButler.exe watch` - drop files into `DataButler_Inbox` next to the exe.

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
  - cleaned in chunks (250,000 rows at a time) so memory stays low; chunks are inserted straight into DuckDB (no pyarrow needed),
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
databutler clean <file> [-o out.xlsx] [--fill keep|auto|median|mean|mode|zero|drop] [--fuzzy]
databutler ask   <file> "<command>" [-o report.xlsx] [-q] [--rows 15] [--ai]
databutler run   <file> "<step1>; <step2>; ..." [-o report.xlsx] [--ai]
databutler chat  <file> [-o report.xlsx] [--ai]  # interactive: type commands/questions, 'quit' saves the report
databutler watch [folder] [--out DIR] [--archive DIR] [--every 60] [--once] [--keep] [--no-auto-charts]
databutler ui   [--port 8501]                    # web app
databutler commands                              # print the cheat sheet
```

Common options: `--sheet NAME` (analyse one sheet), `--fill HOW` (fill missing values during cleaning), `-o PATH` (output workbook), `--fuzzy` (merge near-duplicate category spellings while cleaning), `--ai` (fall back to the configured LLM for free-form questions). `databutler` is also available as `python -m databutler ...`, via `dbtr.bat`, and (if built) `DataButler.exe`.

Exit code is `0` on success and `1` on error; errors are short plain-English messages.

---

## Web app

`databutler ui` (or `DataButler.bat`) starts Streamlit locally on `http://localhost:8501`:

- Drag-and-drop upload of one or several files (or **Load demo file**). Upload related files together and you can `join with other.csv on ID`.
- Cleaning card with metrics and an expander showing the column profile, fixes and insights.
- Suggestion buttons built from your actual columns (summary, totals, chart, growth, top 5, ...).
- **Point & click panel covering every feature** in dropdowns: Look, Calculate & compare, Charts, Sort & top, Filter & missing, Time & growth, **Math column (Excel-like add/subtract/multiply/divide)**, Clean & fix, Columns & text, Join another file. No typing needed; the generated command is shown before it runs.
- Chat box: tables, numbers, charts, summaries, joins, math columns and natural requests (`arrange it by date`, `sum of all colum`, `sum of raw`, `sum of best sell`, `multiply Units by Price as Revenue`, `make a chart of ...`).
- **No dead-end errors**: if a message still cannot be matched, you get a friendly reply with a quick data summary and the best commands for your file (not a red error), and the **Point & click** panel stays available (collapsed) during the chat so you can build any command with dropdowns.
- Sidebar: sheet selector for multi-sheet workbooks, names of the other files available to join, **Download Excel report**, and an **AI assist (optional LLM)** panel with a toggle (plus the full command cheat sheet).
- Multi-series charts (pivot / multi-column group-bys) render grouped bars or multi-line charts; fuzzy suggestions appear as tables you can copy into `merge fuzzy values`.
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
  cli.py       clean / ask / run / chat / watch / ui / commands
  ui.py        Streamlit web app
  guide.py     point-and-click command builders (every feature in dropdowns, incl. Excel-style math)
  fuzzy.py     fuzzy value matching + near-duplicate row detection (advisory until merged)
  llm.py       optional LLM front-end: question -> validated commands (OpenAI-compatible API)
  watch.py     inbox folder watcher: auto-clean + default charts + report per dropped file
examples/
  make_sample.py             generates the messy demo files
  sample_messy_sales.xlsx    demo workbook (Sales 2024, Customers, Targets)
  sample_messy_orders.csv    demo CSV with title rows, semicolons, BDT amounts
  sample_product_costs.csv   lookup table for the join / lookup demo commands
scripts/
  watch_folder.bat           double-click: watch DataButler_Inbox for dropped files
  watch_once.bat             one pass over the inbox (used by the scheduled task)
  setup_watch_task.bat       creates a Windows Task Scheduler job (every 5 minutes)
  remove_watch_task.bat      removes that scheduled job
  build_exe.py               builds dist/DataButler.exe with PyInstaller
packaging/
  databutler_exe.py          entry point for the standalone .exe
streamlit_app.py             entry point for Streamlit Community Cloud (phone/online use)
.streamlit/config.toml       Streamlit theme & upload-limit config
.github/workflows/           tests.yml (CI on every push) + build-exe.yml (Windows exe on tags)
tests/
  test_databutler.py         64 tests: cleaning, parsing, commands, joins, computed columns,
                             growth/forecast/correlation, fuzzy/near-duplicates, multi-series
                             charts, LLM front-end (mocked + local HTTP), folder watcher, big
                             mode, report workbook, UI smoke test + point & click, pasted help
                             lines, every help example executed, suggestions always runnable,
                             date-part filters (pandas vs big mode), typo-tolerant counts,
                             natural sort phrases ('arrange it by date', 'newest first'),
                             every guided-builder command, Excel-style math columns
                             (pandas + big mode), greetings and natural chart requests,
                             sum of all columns/rows (typos like 'sum of all colum'), best
                             seller, and the friendly no-dead-end UI fallback
```

Run the tests:

```powershell
python -m pytest -q
```

The demo workbook is deliberately nasty: merged title banner, a subtitle row, a blank row, padded header names, 124 mixed-format dates (native Excel dates, `dd/mm/yyyy`, ISO, `05 Jan 2024`, `5.1.2024`), currency strings with `৳` and BDT, accounting negatives `(625.00)`, `N/A` values, 6 exact duplicates, a repeated header row, a `TOTAL` row, a footnote, and region/product/payment spellings in 2-4 variants. `databutler clean examples\sample_messy_sales.xlsx` turns it into a clean 118-row table in one command.

---

## Honest limitations

- **The core engine is rule-based, not an LLM.** It covers a wide range of natural phrasings (see `help`); a free-form question outside those patterns gets a clear error, or - if you enable **AI assist** (`--ai` + a configured LLM) - the LLM translates it into regular commands first. The LLM can misread a question or pick the wrong column, but it can never return made-up numbers: its plan is validated, shown to you, and executed by the deterministic engine. With a cloud provider, the column schema (names, types, min/max and up to 8 example values per column, plus your question) is sent to that provider - the data rows are not. Use a local Ollama model if even the schema must stay on your machine.
- Ambiguous numeric dates (e.g. `01/05/2024` with no day > 12 anywhere in the column) are read **day-first** (BD/UK convention). Use `convert ... to date` or fix the source if your file is month-first.
- Only **case/whitespace** spelling variants are merged automatically. Slightly misspelled categories are found by `find fuzzy values` / `merge fuzzy values` (or `clean --fuzzy`); completely different names (`Chittagong` vs `Chattogram`) are still left alone - use `replace ... with ... in ...`. Fuzzy matching is a heuristic: review the suggestion table; the digit guard stops `Zone 1`/`Zone 2` or IDs from merging, but always check before merging important categories.
- **Near-duplicate rows** are checked pairwise on the first 1,500 rows (at most 200 pairs shown, 80% default match). This is not available in big-file mode and not a replacement for a proper entity-resolution / deduplication system.
- The **.exe** is CLI-only (no Streamlit UI, no `.parquet` reading) and is large (~330 MB) because it bundles Python, pandas, NumPy and DuckDB; one-file builds start in ~10-20 s.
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

- Seasonal / Holt-Winters forecasting next to the current linear-trend forecast, plus a forecast chart with a confidence band.
- Entity-resolution review UI for fuzzy merges (tick which suggestions to apply) and fuzzy matching for multi-word address-like columns.
- More chart types: stacked columns, 100% charts, combo charts (bars + line on a secondary axis), box plots and correlation heatmaps.
- Watch-folder notifications (email/Telegram when a report is ready) and an optional incoming-format → output-name rule file.
- Excel add-in / Power Query connector front-end, and a recipe runner (`databutler recipe my_recipe.txt file.xlsx`) for repeatable multi-step pipelines.
- Smaller .exe via a one-folder build (faster start) and code-signing; package the Streamlit UI as an optional desktop app.
