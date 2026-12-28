"""Test suite for DataButler (run with:  pytest -q)."""

from __future__ import annotations

import io
import subprocess
import sys
import zipfile
from pathlib import Path

import numpy as np
import pandas as pd
import pytest

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from databutler import bigdata  # noqa: E402
from databutler.analyze import (  # noqa: E402
    AmbiguousColumn, AnalysisError, ColumnNotFound, aggregate, apply_filter, materialize_groups, parse_conditions,
    parse_group_term, resolve_column,
)
from databutler.clean import clean_dataframe, clean_file, fill_missing_values, parse_number  # noqa: E402
from databutler.commands import CommandError, DataSession, ParseError, parse_command  # noqa: E402
from databutler.ingest import _frame_from_rows, read_file  # noqa: E402

SAMPLE_XLSX = ROOT / "examples" / "sample_messy_sales.xlsx"
SAMPLE_CSV = ROOT / "examples" / "sample_messy_orders.csv"


@pytest.fixture(scope="session", autouse=True)
def _ensure_samples():
    if not SAMPLE_XLSX.exists() or not SAMPLE_CSV.exists():
        subprocess.run([sys.executable, str(ROOT / "examples" / "make_sample.py")], check=True)


# ---------------------------------------------------------------------------
# Cleaning primitives
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("raw,expected", [
    ("$1,234.50", 1234.5),
    ("(500)", -500.0),
    ("12%", 0.12),
    ("\u09f31,200", 1200.0),
    ("1.234,56", 1234.56),
    ("1,00,000", 100000.0),
    ("12,5", 12.5),
    ("1200 BDT", 1200.0),
    (" 42 ", 42.0),
    ("-(75)", -75.0),
    ("abc", None),
    ("", None),
    ("2024-01-05", None),
    ("05/01/2024", None),
    ("nan", None),
    (1234, 1234.0),
    (12.5, 12.5),
    (True, None),
])
def test_parse_number(raw, expected):
    got = parse_number(raw)
    if expected is None:
        assert got is None
    else:
        assert got == pytest.approx(expected)


def test_header_detection_and_auto_clean():
    raw = pd.DataFrame([
        ["SALES REPORT 2024", None, None, None],
        [None, None, None, None],
        ["  Order  Date ", "Region", "Units", "Total Amount"],
        ["05/01/2024", "Dhaka", "5", "\u09f31,200.50"],
        ["2024-01-15", "dhaka", 3, "(500)"],
        ["Jan 20, 2024", "DHAKA", "N/A", "2,000"],
        ["15/01/2024", "Sylhet", 4, None],
        ["05/01/2024", "Dhaka", "5", "\u09f31,200.50"],
        [None, None, None, None],
        ["Order Date", "Region", "Units", "Total Amount"],   # repeated header
        [None, None, None, None],
        ["Total", None, None, "2700"],                        # footer total row
        ["Source: internal system - demo", None, None, None],  # footnote
    ])
    sd = _frame_from_rows(raw, "Test")
    assert sd.header_row == 2
    assert list(sd.df.columns) == ["Order Date", "Region", "Units", "Total Amount"]

    df, rep = clean_dataframe(sd.df, sheet_name="Test", header_row=sd.header_row)
    assert len(df) == 4
    assert list(df.columns) == ["Order Date", "Region", "Units", "Total Amount"]
    assert str(df["Order Date"].dtype).startswith("datetime64")
    assert [d.strftime("%Y-%m-%d") for d in df["Order Date"]] == ["2024-01-05", "2024-01-15", "2024-01-20", "2024-01-15"]
    assert set(df["Region"]) == {"Dhaka", "Sylhet"}
    assert int((df["Region"] == "Dhaka").sum()) == 3
    assert df["Units"].iloc[0] == 5.0 and df["Units"].iloc[1] == 3.0
    assert pd.isna(df["Units"].iloc[2]) and df["Units"].iloc[3] == 4.0
    assert df["Total Amount"].iloc[0] == pytest.approx(1200.5)
    assert df["Total Amount"].iloc[1] == pytest.approx(-500.0)
    assert pd.isna(df["Total Amount"].iloc[3])
    assert rep.duplicates_removed == 1
    assert rep.get("junk_rows_removed") == 2
    assert rep.rows_after == 4 and rep.cols_after == 4
    assert "clean" in rep.headline().lower() or "fixed" in rep.headline().lower()
    assert rep.insights  # auto insights exist


def test_clean_keeps_identifiers_as_text_and_fills_missing(tmp_path):
    raw = pd.DataFrame({
        "Phone": ["01712345678", "+8801812345678", "01712345678", "n/a"],
        "Zip": ["0171", "0172", "0173", "0174"],
        "Code": ["1234567890123", "1234567890124", "1234567890125", "1234567890126"],
        "Active": ["Yes", "no", "TRUE", "N/A"],
        "Score": ["10", "20", "N/A", "30"],
        "City": ["Dhaka", " dhaka ", "SYLHET", "Sylhet"],
    })
    df, rep = clean_dataframe(raw)
    assert df["Phone"].dtype == object and df["Phone"].iloc[0] == "01712345678"
    assert df["Phone"].iloc[1] == "+8801812345678"
    assert pd.isna(df["Phone"].iloc[3])
    assert df["Zip"].iloc[0] == "0171" and df["Code"].iloc[0] == "1234567890123"
    assert str(df["Active"].dtype) == "boolean" and bool(df["Active"].iloc[0]) is True and pd.isna(df["Active"].iloc[3])
    assert df["Score"].iloc[2] != df["Score"].iloc[2]  # NaN
    assert set(df["City"]) == {"Dhaka", "Sylhet"}
    assert int((df["City"] == "Dhaka").sum()) == 2

    filled, changes = fill_missing_values(df, "auto")
    assert int(filled.isna().sum().sum()) == 0
    assert any("Filled" in c for c in changes)
    assert filled["Score"].iloc[2] == pytest.approx(20.0)
    skipped, notes = fill_missing_values(df, "mean", ["Phone"])
    assert any("Skipped 'Phone'" in n for n in notes)
    dropped, ch = fill_missing_values(df, "drop", ["Phone"])
    assert len(dropped) == 3 and "Dropped 1" in ch[0]


def test_csv_with_preamble_and_quotes(tmp_path):
    p = tmp_path / "orders.csv"
    p.write_text(
        "Monthly export; generated by system\n\n"
        "order id;order_date;city;amount;note\n"
        '1001;05/01/2024;Dhaka;"1.234,50";"paid, in full"\n'
        "1002;2024-01-06;dhaka;2000;N/A\n"
        "1003;15/01/2024;Sylhet;3000;\n",
        encoding="utf-8",
    )
    sd = read_file(p)[0]
    assert sd.header_row == 2
    df, rep = clean_dataframe(sd.df, header_row=sd.header_row)
    assert list(df.columns) == ["order id", "order_date", "city", "amount", "note"]
    assert len(df) == 3
    assert df["amount"].tolist() == [1234.5, 2000.0, 3000.0]
    assert df["order_date"].iloc[0].strftime("%Y-%m-%d") == "2024-01-05"
    assert df["city"].nunique() == 2
    assert pd.isna(df["note"].iloc[1]) and pd.isna(df["note"].iloc[2])
    assert df["note"].iloc[0] == "paid, in full"
    assert rep.get("sentinel_fixed") == 2  # "N/A" plus the empty trailing field


def test_clean_file_sample_workbook():
    sheets = clean_file(SAMPLE_XLSX)
    by_name = {s.name: s for s in sheets}
    assert {"Sales 2024", "Customers", "Targets"} <= set(by_name)
    sales = by_name["Sales 2024"]
    assert (sales.report.rows_before, sales.report.rows_after) == (126, 118)
    assert sales.report.duplicates_removed == 6
    assert sales.report.get("junk_rows_removed") == 2
    assert str(sales.df["Order Date"].dtype).startswith("datetime64")
    assert sales.df["Total Amount"].max() == pytest.approx(104500.0)
    assert pd.api.types.is_numeric_dtype(sales.df["Units"])
    assert str(sales.df["REGION"].dtype) == "object"
    assert "dhaka" not in set(sales.df["REGION"])
    assert set(sales.df["Payment Status"].dropna()) == {"Paid", "Pending", "Overdue", "Refund"}
    cust = by_name["Customers"]
    assert cust.report.rows_after == 30
    assert cust.df["Phone"].iloc[0] in {"01712345678", "+8801812345678"}
    assert str(cust.df["Active?"].dtype) == "boolean"
    csv_sheets = clean_file(SAMPLE_CSV)
    cdf, crep = csv_sheets[0].df, csv_sheets[0].report
    assert list(cdf.columns) == ["order id", "order_date", "city", "amount", "status"]
    assert len(cdf) == 61 and cdf["city"].nunique() == 3


# ---------------------------------------------------------------------------
# Column resolution, filters, aggregation
# ---------------------------------------------------------------------------

def test_resolve_column_variants():
    df = pd.DataFrame(columns=["Total Sales (USD)", "Sales", "Region", "Region Code", "Order Date", "Delivery Date"])
    assert resolve_column(df, "sales") == "Sales"
    assert resolve_column(df, "total sales") == "Total Sales (USD)"
    assert resolve_column(df, "regions") == "Region"
    assert resolve_column(df, "region code") == "Region Code"
    assert resolve_column(df, "sales (usd)") == "Total Sales (USD)"
    assert resolve_column(df, "salesusd") == "Total Sales (USD)"
    with pytest.raises(AmbiguousColumn):
        resolve_column(df, "date")
    with pytest.raises(ColumnNotFound):
        resolve_column(df, "revenue")


def test_filters_and_temporal_grouping():
    df = pd.DataFrame({
        "Region": ["Dhaka", "dhaka", "Sylhet", None, "Dhaka"],
        "Units": [5, 3, 4, 2, 10],
        "Amount": [1200.5, 500.0, 2000.0, 300.0, 800.0],
        "Date": pd.to_datetime(["2024-01-05", "2024-02-10", "2024-01-20", None, "2024-02-15"]),
        "Status": ["Paid", "Pending", "Paid", "Overdue", "Paid"],
    })
    view, descs, mask = apply_filter(df, "region = Dhaka and amount > 1000")
    assert len(view) == 1 and view["Amount"].iloc[0] == 1200.5
    assert descs == ["Region = Dhaka", "Amount > 1,000"]
    view, descs, _ = apply_filter(df, "region in Dhaka, Sylhet and units >= 4")
    assert len(view) == 3
    view, _, _ = apply_filter(df, "region is empty")
    assert len(view) == 1
    view, _, _ = apply_filter(df, "status != Paid")
    assert len(view) == 2
    view, _, _ = apply_filter(df, "status contains pend")
    assert len(view) == 1

    g = parse_group_term(df, "month")
    assert g[0] == "Month" and g[2] is True
    out = aggregate(df, ["Amount"], "sum", [g])
    assert out["Month"].tolist() == ["2024-01", "2024-02", "(blank)"]
    assert out["Total Amount"].tolist() == [3200.5, 1300.0, 300.0]

    # filter + temporal grouping must regroup on the filtered rows only
    gv = materialize_groups(view, [g])
    assert len(gv[0][1]) == len(view)


def test_command_parse_basics():
    df = pd.DataFrame({"Sales": [1.0, 2.0], "Region": ["A", "B"], "Order Date": pd.to_datetime(["2024-01-01", "2024-02-01"])})
    st = parse_command("what is the total sales by region?", df)
    assert st.action == "aggregate" and st.args["agg"] == "sum" and st.args["values"] == ["Sales"]
    assert [g[0] for g in st.args["groups"]] == ["Region"]
    st = parse_command("chart bar of average sales by month where region = A", df)
    assert st.action == "aggregate" and st.chart == "bar" and st.args["filter"] == "region = A"
    assert st.args["agg"] == "mean"
    with pytest.raises(ParseError):
        parse_command("blah blah nonsense", df)
    with pytest.raises((AnalysisError, CommandError)):
        parse_command("total profit by region", df)


# ---------------------------------------------------------------------------
# Sessions on the messy workbook
# ---------------------------------------------------------------------------

def _session(tmp_path, sheet=None):
    return DataSession(SAMPLE_XLSX, sheet=sheet, output_dir=tmp_path, relative_base=tmp_path)


def test_readonly_questions_on_sample(tmp_path):
    s = _session(tmp_path)
    total = float(s.df["Total Amount"].sum())

    r = s.execute("total amount by region")[0]
    assert r.kind == "table" and len(r.df) == 6
    assert r.df["Total Amount"].sum() == pytest.approx(total)
    assert r.df["Total Amount"].is_monotonic_decreasing

    r = s.execute("average unit price by product")[0]
    assert len(r.df) == 5 and set(r.df.columns) == {"Product", "Average Unit Price (BDT)"}
    assert r.df.set_index("Product").loc["Premium Plan", "Average Unit Price (BDT)"] == 5000

    r = s.execute("total amount where region = Dhaka and product = Widget A")[0]
    assert r.kind == "scalar" and r.value == pytest.approx(44842.5)

    r = s.execute("total amount by region where region in Dhaka, Sylhet")[0]
    assert len(r.df) == 2
    expected = s.df[s.df["REGION"].isin(["Dhaka", "Sylhet"])].groupby("REGION")["Total Amount"].sum().to_dict()
    got = dict(zip(r.df["REGION"], r.df["Total Amount"]))
    assert got == pytest.approx(expected)

    r = s.execute("total amount by month")[0]
    assert len(r.df) == 12 and r.df["Month"].iloc[0] == "2024-01"
    assert r.df["Total Amount"].iloc[0] == pytest.approx(114430.0)

    r = s.execute("top 5 customers by total amount")[0]
    assert len(r.df) == 5 and r.df.iloc[:, 1].is_monotonic_decreasing

    r = s.execute("which region has the highest total amount")[0]
    assert len(r.df) == 1
    expected_region = s.df.groupby("REGION")["Total Amount"].sum().idxmax()
    assert r.df.iloc[0, 0] == expected_region

    r = s.execute("how many rows")[0]
    assert r.kind == "scalar" and r.value == 118

    r = s.execute("count by payment status")[0]
    assert r.df["Count"].sum() == 118

    r = s.execute("show 3 rows")[0]
    assert len(r.df) == 3

    r = s.execute("top 5 rows by total amount")[0]
    assert r.df["Total Amount"].iloc[0] == 104500 and len(r.df) == 5

    r = s.execute("sum of total amount and units")[0]
    assert r.kind == "table" and len(r.df) == 2

    r = s.execute("summary")[0]
    assert r.kind == "summary" and len(r.df) == 8

    r = s.execute("histogram of total amount")[0]
    assert r.kind == "chart" and r.chart["type"] == "column"
    r = s.execute("scatter total amount vs units")[0]
    assert r.kind == "chart" and r.chart["type"] == "scatter"

    # chart it -> charts the previous result
    s.execute("total amount by month")
    r = s.execute("chart it")[0]
    assert r.kind == "chart" and r.chart["type"] == "line" and r.df["Total Amount"].iloc[0] == pytest.approx(114430.0)

    # friendly error, no crash
    with pytest.raises(CommandError):
        s.execute("total sales by region")


def test_organise_pipeline_and_persistence(tmp_path):
    s = _session(tmp_path)
    assert "No duplicate" in s.execute("remove duplicates")[0].message
    r = s.execute("fill missing in Units with median")[0]
    assert "Filled 5" in r.message and s.df["Units"].isna().sum() == 0
    s.execute("fill missing in Total Amount with 0")
    s.execute("fill missing in Payment Status with Unknown")
    r = s.execute("add column Net = Total Amount * 0.9")[0]
    assert "Net" in s.df.columns and s.df["Net"].iloc[0] == pytest.approx(s.df["Total Amount"].iloc[0] * 0.9)
    s.execute("rename REGION to Region")
    r = s.execute("replace Refund with Returned in Payment Status")[0]
    assert "3 cell" in r.message and "Refund" not in set(s.df["Payment Status"])
    r = s.execute("total Net by Region")[0]
    assert len(r.df) == 6
    r2 = s.execute("chart it")[0]
    assert r2.kind == "chart" and r2.chart["x"] == "Region"

    # filter narrows the working table; undo restores it
    r = s.execute("filter region = Dhaka and payment status = Paid")[0]
    kept = len(s.df)
    assert 0 < kept < 118 and "Kept" in r.message
    r = s.execute("total amount by product")[0]
    assert r.message.startswith("5 row(s) from")
    s.execute("undo")
    assert len(s.df) == 118

    # sort mutates and shows top rows
    r = s.execute("sort by Net desc")[0]
    assert s.df["Net"].is_monotonic_decreasing and len(r.df) == 50

    # remove duplicates on a subset column
    s.execute("keep columns Region, Net, Payment Status")
    r = s.execute("remove duplicates on Region")[0]
    assert "duplicate" in r.message and len(s.df) == 6

    out = tmp_path / "sales_work.xlsx"
    r = s.execute(f"save as {out.name}")[0]
    assert out.exists() and "Saved" in r.message
    with zipfile.ZipFile(out) as z:
        names = z.namelist()
    assert "xl/workbook.xml" in names


def test_structure_commands_on_customers_sheet(tmp_path):
    s = _session(tmp_path, sheet="Customers")
    assert s.active_name == "Customers" and len(s.df) == 30
    r = s.execute("split Name by space into First, Last")[0]
    assert {"First", "Last"} <= set(s.df.columns)
    r = s.execute("merge First and Last into Full Name with space")[0]
    assert s.df["Full Name"].iloc[0] == "Rahim Uddin"
    r = s.execute("convert Age to number")[0]
    assert pd.api.types.is_numeric_dtype(s.df["Age"])
    s.execute("fill missing in Age with median")
    assert s.df["Age"].isna().sum() == 0
    s.execute("fill missing in Active? with No")
    assert s.df["Active?"].isna().sum() == 0
    r = s.execute("total Age by City")[0]
    assert len(r.df) == 5
    r = s.execute("drop columns Email, Phone")[0]
    assert "Email" not in s.df.columns and "Phone" not in s.df.columns
    r = s.execute("keep columns Full Name, City, First, Age, Active?")[0]
    assert list(s.df.columns) == ["Full Name", "City", "First", "Age", "Active?"]
    s.execute("rename Full Name to Customer")
    r = s.execute("remove duplicates on Customer")[0]
    assert len(s.df) == 10 and "20 duplicate" in r.message
    r = s.execute("filter active = yes")[0]
    assert len(s.df) >= 5 and set(s.df["Active?"]) == {True}
    r = s.execute("drop rows with missing values")[0]
    assert "No rows" in r.message or s.df.isna().sum().sum() == 0
    c = s.execute("columns")[0]
    assert "Customer" in c.message


def test_chart_and_report_workbook(tmp_path):
    s = _session(tmp_path)
    s.execute("total amount by region")
    s.execute("chart total amount by month")
    s.execute("pie chart of total amount by payment status")
    s.execute("add column Net = Total Amount * 0.9")
    out = tmp_path / "report.xlsx"
    s.save_report(out)
    assert out.exists() and out.stat().st_size > 10_000

    from openpyxl import load_workbook

    wb = load_workbook(out, data_only=True)
    names = wb.sheetnames
    assert names[0] == "Summary"
    assert "Cleaned Data" in names and "Working Data" in names
    assert "Total Amount by Month" in names and "Total Amount by Payment Status" in names
    month_ws = wb["Total Amount by Month"]
    assert len(month_ws._charts) == 1
    pie_ws = wb["Total Amount by Payment Status"]
    assert len(pie_ws._charts) == 1
    cleaned = wb["Cleaned Data"]
    headers = [c.value for c in cleaned[1]]
    assert headers == ["Order Date", "Customer Name", "REGION", "Product", "Units", "Unit Price (BDT)", "Total Amount", "Payment Status"]
    assert cleaned.max_row == 119  # header + 118 clean rows
    summary_text = " ".join(str(c.value) for row in wb["Summary"].iter_rows() for c in row if c.value is not None)
    assert "DataButler Report" in summary_text and "Answers & results" in summary_text
    assert "Total Amount by Month" in summary_text and "Net" in summary_text

    data = s.report_bytes()
    assert data[:2] == b"PK" and len(data) > 10_000
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        assert any(n.startswith("xl/charts/chart") for n in z.namelist())


# ---------------------------------------------------------------------------
# Big-file mode (chunked cleaning + DuckDB)
# ---------------------------------------------------------------------------

@pytest.fixture()
def big_csv(tmp_path):
    import csv
    import random
    from datetime import datetime, timedelta

    rng = random.Random(3)
    path = tmp_path / "big_orders.csv"
    regions = {"Dhaka": ["Dhaka", "dhaka", " DHAKA "], "Sylhet": ["Sylhet", "sylhet"], "Khulna": ["Khulna"]}
    products = {"Widget A": 450, "Gadget B": 1200}
    statuses = ["Paid", "paid", "Pending", "Overdue"]
    n = 9000
    start = datetime(2024, 1, 1)
    rows = []
    for i in range(n):
        d = start + timedelta(days=rng.randint(0, 200))
        ds = d.strftime("%d/%m/%Y") if i % 2 else d.strftime("%Y-%m-%d")
        if i % 997 == 0:
            ds = "not a date"
        region = rng.choice(regions[rng.choice(list(regions))])
        prod = rng.choice(list(products))
        units = rng.randint(1, 9)
        amount = units * products[prod]
        amt = f"{amount:,}.00" if i % 5 == 0 else str(amount)
        if i % 131 == 0:
            amt = "N/A"
        rows.append([f"ORD-{i:05d}", ds, region, prod, str(units), amt, rng.choice(statuses)])
    with open(path, "w", encoding="utf-8", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["order id", "order_date", "region", "product", "units", "amount", "status"])
        for r in rows:
            w.writerow(r)
        for r in rows[:12]:          # duplicates placed at the end (other chunk)
            w.writerow(r)
        w.writerow([])
        w.writerow(["", "", "", "", "TOTAL", "99999999", ""])
        w.writerow(["Source: generated test file - amounts in BDT"])
    return path, n


def test_big_mode_chunked_cleaning_and_sql_commands(tmp_path, big_csv, monkeypatch):
    path, n = big_csv
    monkeypatch.setattr(bigdata, "BIG_CHUNK_ROWS", 2500)
    monkeypatch.setattr(bigdata, "BIG_SAMPLE_ROWS", 800)

    out = tmp_path / "out"
    s = DataSession(path, force_big=True, output_dir=out, relative_base=out)
    assert s.big is True
    rep = s.active.report
    assert rep.rows_after == n
    assert rep.duplicates_removed == 12
    assert rep.get("junk_rows_removed") == 2
    assert s.big_cleaned_csv is not None and s.big_cleaned_csv.exists()
    assert s.active.df["region"].nunique() == 3
    assert list(s.active.df.columns) == ["order id", "order_date", "region", "product", "units", "amount", "status"]

    # compare with the pandas path on the same file
    sp = DataSession(path, force_big=False, output_dir=out, relative_base=out)
    assert sp.active.report.rows_after == n
    for cmd in ["total amount by region", "average amount by region and product", "count by status", "total amount by month"]:
        a = s.execute(cmd)[0].df
        b = sp.execute(cmd)[0].df
        key = list(a.columns)
        a = a.sort_values(key).reset_index(drop=True)
        b = b.sort_values(key).reset_index(drop=True)
        assert a.shape == b.shape, cmd
        num = a.select_dtypes("number").columns
        assert np.allclose(a[num].to_numpy(dtype=float), b[num].to_numpy(dtype=float)), cmd

    r = s.execute("total amount where region = Dhaka and amount > 5000")[0]
    assert r.kind == "scalar" and r.value and r.value > 0
    r = s.execute("total amount by month where order_date >= 2024-03-01")[0]
    assert len(r.df) >= 6 and "(blank)" not in set(r.df["Month"])

    r = s.execute("filter region = Sylhet and status = Paid")[0]
    kept = len(s.df)  # schema sample is small, ask engine for truth
    assert "Kept" in r.message
    total_after_filter = s.engine.count()
    assert 0 < total_after_filter < n
    r = s.execute("total amount by product")[0]
    assert r.message.startswith("2 row(s) from")
    r = s.execute("chart it")[0]
    assert r.kind == "chart"

    s.execute("undo")
    assert s.engine.count() == n

    r = s.execute("fill missing in amount with median")[0]
    assert "Filled" in r.message
    r = s.execute("add column Net = amount * 0.9")[0]
    assert "Net" in [str(c) for c in s.df.columns]
    assert "Net" in [str(c) for c in s.engine.refresh_schema().columns]
    r = s.execute("total Net by region")[0]
    assert len(r.df) == 3
    r = s.execute("rename region to Region")[0]
    assert "Renamed" in r.message
    r = s.execute("drop columns status")[0]
    assert "status" not in [str(c) for c in s.df.columns]
    r = s.execute("top 3 rows by Net")[0]
    assert len(r.df) == 3
    r = s.execute("pivot total amount by Region and product")[0]
    assert r.df.shape[0] == 3 and r.df.shape[1] == 3
    r = s.execute("summary")[0]
    assert r.kind == "summary" and len(r.df) >= 5
    r = s.execute("histogram of amount")[0]
    assert r.kind == "chart"

    report = out / "big_report.xlsx"
    r = s.execute(f"save as {report.name}")[0]
    assert report.exists()
    data_csv = out / "big_report_data.csv"
    assert data_csv.exists() and s.big_data_csv == data_csv
    from openpyxl import load_workbook
    wb = load_workbook(report, data_only=True)
    assert wb.sheetnames[0] == "Summary" and "Working Data" in wb.sheetnames and "Cleaned Data" in wb.sheetnames
    summary_text = " ".join(str(c.value) for row in wb["Summary"].iter_rows() for c in row if c.value is not None)
    assert "Full cleaned data saved to" in summary_text and "Full working data saved to" in summary_text
    assert len(s.report_bytes()) > 10_000


def test_big_mode_errors_are_friendly(tmp_path, big_csv, monkeypatch):
    path, _n = big_csv
    monkeypatch.setattr(bigdata, "BIG_CHUNK_ROWS", 3000)
    monkeypatch.setattr(bigdata, "BIG_SAMPLE_ROWS", 900)
    out = tmp_path / "out"
    s = DataSession(path, force_big=True, output_dir=out, relative_base=out)
    with pytest.raises(CommandError):
        s.execute("total amount by nonexistent column")
    with pytest.raises(CommandError):
        s.execute("total product by region")   # text column cannot be summed
    with pytest.raises(CommandError):
        s.execute("blah blah")
    r = s.execute("undo")[0]
    assert "Nothing to undo" in r.message


# ---------------------------------------------------------------------------
# Web UI smoke test
# ---------------------------------------------------------------------------

def test_streamlit_ui_smoke():
    from streamlit.testing.v1 import AppTest

    at = AppTest.from_file(str(ROOT / "databutler" / "ui.py"), default_timeout=120)
    at.run()
    assert not at.exception
    at.button(key="btn_demo").click().run()
    assert not at.exception
    labels = [m.label for m in at.metric]
    assert "Rows" in labels and "Cells fixed" in labels
    at.chat_input[0].set_value("total amount by region").run()
    assert not at.exception
    assert any("Total Amount by REGION" in m.value for m in at.markdown)
    at.chat_input[0].set_value("chart total amount by month").run()
    assert not at.exception
    at.chat_input[0].set_value("remove duplicates; fill missing in Units with median; add column Net = Total Amount * 0.9").run()
    assert not at.exception
    at.chat_input[0].set_value("this is not a command").run()
    assert not at.exception
    assert any("Error:" in e.value for e in at.error)
    at.chat_input[0].set_value("summary").run()
    assert not at.exception
    assert len(at.get("download_button")) == 1
