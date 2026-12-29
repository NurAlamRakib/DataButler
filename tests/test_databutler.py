"""Test suite for DataButler (run with:  pytest -q)."""

from __future__ import annotations

import io
import json
import shutil
import subprocess
import sys
import threading
import zipfile
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path

import numpy as np
import pandas as pd
import pytest

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from databutler import bigdata, cli  # noqa: E402
from databutler import fuzzy as fz  # noqa: E402
from databutler import guide as gd  # noqa: E402
from databutler import llm  # noqa: E402
from databutler import watch as watch_mod  # noqa: E402
from databutler.analyze import (  # noqa: E402
    AmbiguousColumn, AnalysisError, ColumnNotFound, _COND_RE, _cond_op, aggregate, apply_filter, forecast_table,
    growth_table, materialize_groups, parse_conditions, parse_group_term, resolve_column,
)
from databutler.clean import clean_dataframe, clean_file, fill_missing_values, parse_number  # noqa: E402
from databutler.commands import HELP_SECTIONS, CommandError, DataSession, ParseError, parse_command  # noqa: E402
from databutler.ingest import _frame_from_rows, read_file  # noqa: E402
from databutler.suggest import growth_period, suggestions  # noqa: E402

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


def test_timezone_aware_timestamps_in_csv(tmp_path):
    """ISO timestamps with +00:00 / Z / other offsets must not crash cleaning (Excel has no timezones)."""
    p = tmp_path / "with_tz.csv"
    p.write_text(
        "When,Region,Amount\n"
        "2026-12-06 13:12:40+00:00,North,10\n"
        "2026-12-07 08:00:00+00:00,South,20\n"
        "2026-12-08 09:30:00+05:00,North,30\n"
        "2026-12-09T10:00:00Z,North,40\n"
        "not a date,South,50\n"
        "2027-01-10 11:00:00,South,60\n",
        encoding="utf-8",
    )
    s = DataSession(p, output_dir=tmp_path, relative_base=tmp_path)
    assert str(s.df["When"].dtype) == "datetime64[ns]"          # naive, Excel-friendly
    assert s.df["When"].iloc[0] == pd.Timestamp("2026-12-06 13:12:40")
    assert s.df["When"].iloc[2] == pd.Timestamp("2026-12-08 04:30:00")   # +05:00 converted to UTC
    assert s.df["When"].iloc[3] == pd.Timestamp("2026-12-09 10:00:00")
    assert pd.isna(s.df["When"].iloc[4]) and s.df["When"].iloc[5] == pd.Timestamp("2027-01-10 11:00:00")
    assert any("timezone" in c.lower() for c in s.active.report.changes)
    assert "timezone" in s.active.report.headline().lower() or any("timezone" in p.fixes[0].lower() for p in s.active.report.columns if p.fixes)

    r = s.execute("chart total Amount by Region")[0]
    assert r.kind == "chart" and len(r.df) == 2
    r = s.execute("growth of Amount by month")[0]
    assert r.kind == "table" and r.df["Month"].tolist() == ["2026-12", "2027-01", "(blank)"]
    assert r.df["Total Amount"].iloc[:2].tolist() == [100.0, 60.0]          # the unreadable date lands in "(blank)"
    assert r.df["Growth (%)"].iloc[1] == pytest.approx(-40.0)
    out = tmp_path / "tz_report.xlsx"
    s.save_report(out)
    from openpyxl import load_workbook

    wb = load_workbook(out, data_only=True)
    ws = wb["Cleaned Data"]
    assert ws.max_row == 7                                 # header + 6 rows, no crash from tz-aware values
    assert wb.sheetnames[0] == "Summary"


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
# Lookups / joins, computed columns, time intelligence & statistics
# ---------------------------------------------------------------------------

def test_join_and_lookup_from_file_and_sheet(tmp_path):
    s = _session(tmp_path)
    r = s.execute("lookup Category, Unit Cost (BDT), Supplier from sample_product_costs.csv by Product")[0]
    assert "added Category, Unit Cost (BDT), Supplier" in r.message
    assert "Matched 118 of 118" in r.message
    assert {"Category", "Unit Cost (BDT)", "Supplier"} <= set(s.df.columns)
    by_product = s.df.set_index("Product")
    assert by_product.loc["Premium Plan", "Supplier"].iloc[0] == "CloudSuite"
    assert by_product.loc["Widget A", "Unit Cost (BDT)"].iloc[0] == pytest.approx(280.0)

    # joining again adds nothing new and says so
    r = s.execute("join with sample_product_costs.csv on Product")[0]
    assert "Nothing new to add" in r.message and "already exist" in r.message

    # join another sheet of the same workbook; right-hand header has different casing ("Region" vs "REGION")
    r = s.execute("join with Targets on REGION")[0]
    assert "added Target 2025 (BDT), Owner" in r.message
    assert "Matched 115 of 118" in r.message and "3 row(s) had no match" in r.message
    assert s.df["Target 2025 (BDT)"].notna().sum() == 115
    assert s.df.loc[s.df["REGION"] == "Dhaka", "Owner"].dropna().unique().tolist() == ["R. Uddin"]

    # calculated column using the looked-up value, then aggregate by the looked-up category
    s.execute("add column Cost = Units * Unit Cost (BDT)")
    row = s.df.dropna(subset=["Cost"]).iloc[0]
    assert row["Cost"] == pytest.approx(row["Units"] * row["Unit Cost (BDT)"])
    r = s.execute("total Cost by Category")[0]
    assert set(r.df["Category"]) == {"Hardware", "Services", "Subscription"}
    expected_total = float((s.df["Units"] * s.df["Unit Cost (BDT)"]).sum())
    assert r.df["Total Cost"].sum() == pytest.approx(expected_total)

    # undo restores the pre-join table (no lookup columns)
    s.execute("undo")
    assert "Category" in s.df.columns          # undo removed the Cost column only
    s.execute("undo")                           # undo the Targets join
    assert "Target 2025 (BDT)" not in s.df.columns
    s.execute("undo")                           # undo the product cost lookup
    assert "Supplier" not in s.df.columns


def test_join_unmatched_duplicates_and_inner(tmp_path):
    (tmp_path / "prices.csv").write_text(
        "Product;Price;Note\nWidget A;10;first\nWidget A;99;duplicate\nGadget B;20;second\n", encoding="utf-8"
    )
    s = _session(tmp_path)
    r = s.execute("join with prices.csv on Product")[0]
    assert "added Price, Note" in r.message
    assert "duplicate key row(s)" in r.message and "first match used" in r.message
    matched_rows = s.df["Product"].isin(["Widget A", "Gadget B"])
    assert s.df["Price"].notna().sum() == int(matched_rows.sum())
    # first match wins for duplicated keys
    assert s.df.loc[s.df["Product"] == "Widget A", "Price"].dropna().unique().tolist() == [10.0]
    assert s.df.loc[~matched_rows, "Price"].isna().all()

    # inner join keeps only matching rows
    t = _session(tmp_path)
    r = t.execute("inner join with prices.csv on Product")[0]
    assert len(t.df) == int(matched_rows.sum()) and "Inner join kept" in r.message

    # lookup of a single missing column and error cases
    u = _session(tmp_path)
    r = u.execute("lookup Note from prices.csv by Product")[0]
    assert "added Note" in r.message and "Price" not in u.df.columns
    with pytest.raises(CommandError):
        u.execute("lookup Missing Column from prices.csv by Product")
    with pytest.raises(CommandError):
        u.execute("join with no_such_file_xyz.csv on Product")
    with pytest.raises(CommandError):
        u.execute("join with prices.csv on Not A Column")


def test_computed_columns_if_share_running_rank_round(tmp_path):
    s = _session(tmp_path)
    r = s.execute("add column Segment = if Total Amount > 50000 then High else Low")[0]
    assert "13 of 118 row(s) matched" in r.message
    assert set(s.df["Segment"]) == {"High", "Low"} and int((s.df["Segment"] == "High").sum()) == 13

    r = s.execute("add column Big = if region = Dhaka and Total Amount > 50000 then 1 else 0")[0]
    expected = ((s.df["REGION"] == "Dhaka") & (s.df["Total Amount"] > 50000)).sum()
    assert s.df["Big"].sum() == pytest.approx(float(expected))
    r = s.execute("add column IsPaid = if Payment Status = Paid then Yes else No")[0]
    assert set(s.df["IsPaid"]) == {"Yes", "No"}
    assert int((s.df["IsPaid"] == "Yes").sum()) == int((s.df["Payment Status"] == "Paid").sum())

    # share of the total within each region adds up to 100% per region
    s.execute("add column Share = percentage of Total Amount by REGION")
    grp = s.df.groupby("REGION")["Share"].sum()
    assert all(abs(v - 100.0) < 0.05 for v in grp)
    assert s.df.dropna(subset=["Share"])["Share"].abs().le(100).all()   # negative amounts give negative shares

    # running total ordered by date reaches the grand total
    r = s.execute("add column Cum = running total of Total Amount by Order Date")[0]
    assert s.df["Cum"].max() == pytest.approx(float(s.df["Total Amount"].sum()))
    ordered = s.df.sort_values("Order Date", kind="mergesort")
    expected_cum = ordered["Total Amount"].cumsum()
    assert np.allclose(ordered["Cum"].astype(float), expected_cum.astype(float), equal_nan=True)

    # rounding
    r = s.execute("add column Rounded = round Total Amount to 0")[0]
    assert s.df["Rounded"].dropna().map(lambda v: float(v).is_integer()).all()
    r = s.execute("round Units to 0")[0]
    assert "Rounded 'Units' to 0" in r.message
    assert s.df["Units"].dropna().map(lambda v: float(v).is_integer()).all()

    # ranking (highest = 1, ties share the same rank)
    r = s.execute("add column Sales Rank = rank by Total Amount")[0]
    assert s.df.loc[s.df["Total Amount"].idxmax(), "Sales Rank"] == 1
    n_max = int((s.df["Total Amount"] == s.df["Total Amount"].max()).sum())
    assert int((s.df["Sales Rank"] == 1).sum()) == n_max
    assert s.df["Sales Rank"].min() == 1
    r = s.execute("rank by Total Amount asc")[0]
    assert s.df.loc[s.df["Total Amount"].idxmin(), "Rank"] == 1
    assert "Added column 'Rank'" in r.message

    # duplicate column name is refused
    with pytest.raises(CommandError):
        s.execute("add column Segment = if Total Amount > 1 then A else B")
    assert s.execute("undo")[0]  # undo the asc rank


def test_date_difference_and_conditional_on_custom_csv(tmp_path):
    p = tmp_path / "shipments.csv"
    p.write_text(
        "Order Date,Ship Date,Amount,Region\n"
        "2024-01-01,2024-01-04,100,North\n"
        "2024-01-10,2024-01-10,250,South\n"
        "2024-01-15,2024-02-04,420,North\n",
        encoding="utf-8",
    )
    s = DataSession(p, output_dir=tmp_path, relative_base=tmp_path)
    r = s.execute("add column Days = days between Order Date and Ship Date")[0]
    assert s.df["Days"].tolist() == [3.0, 0.0, 20.0]
    assert "range 0 to 20 days" in r.message
    s.execute("add column Priority = if Days > 10 then Late else On Time")
    assert s.df["Priority"].tolist() == ["On Time", "On Time", "Late"]
    with pytest.raises(CommandError):
        s.execute("add column Bad = days between Order Date and Region")
    with pytest.raises((CommandError, AnalysisError)):
        s.execute("add column Bad2 = if Missing Col > 5 then A else B")


def test_growth_running_total_share_correlation_forecast(tmp_path):
    s = _session(tmp_path)

    r = s.execute("growth of total amount by month")[0]
    assert list(r.df.columns) == ["Month", "Total Amount", "Previous", "Growth (%)"]
    assert len(r.df) == 12 and pd.isna(r.df["Growth (%)"].iloc[0])
    assert r.df["Growth (%)"].iloc[1] == pytest.approx(round((256762.5 / 114430.0 - 1) * 100, 2))
    assert "latest growth" in r.message
    r = s.execute("chart growth of total amount by month")[0]
    assert r.kind == "chart" and r.chart["series"] == ["Growth (%)"] and r.chart["type"] == "line"
    r = s.execute("monthly growth of total amount")[0]
    assert len(r.df) == 12 and r.chart is None
    r = s.execute("yoy growth of total amount by month")[0]
    assert r.df["Growth (%)"].isna().all() and "no comparable previous period" in r.message

    r = s.execute("running total of total amount by month")[0]
    assert list(r.df.columns) == ["Month", "Total Amount", "Running Total"]
    assert r.df["Running Total"].iloc[-1] == pytest.approx(2414007.5)
    assert r.df["Running Total"].is_monotonic_increasing
    r = s.execute("chart running total of total amount by month")[0]
    assert r.kind == "chart" and r.chart["series"] == ["Running Total"]

    r = s.execute("share of total amount by region")[0]
    assert {"REGION", "Total Amount", "Share (%)"} <= set(r.df.columns)
    assert r.df["Share (%)"].sum() == pytest.approx(100.0, abs=0.1)
    assert r.df.iloc[0]["REGION"] == "Rajshahi" and r.df.iloc[0]["Share (%)"] == pytest.approx(30.02)
    r = s.execute("chart share of total amount by region")[0]
    assert r.kind == "chart" and r.chart["series"] == ["Share (%)"]

    r = s.execute("correlation units and total amount")[0]
    expected = s.df["Units"].corr(s.df["Total Amount"])
    expected_n = s.df[["Units", "Total Amount"]].dropna().shape[0]
    assert r.kind == "scalar" and r.value == pytest.approx(round(expected, 4), abs=1e-3)
    assert "positive" in r.message and f"n = {expected_n}" in r.message

    r = s.execute("forecast total amount by month for next 3 months")[0]
    assert list(r.df.columns) == ["Month", "Actual", "Forecast"]
    assert len(r.df) == 15
    assert r.df["Month"].iloc[-3:].tolist() == ["2025-01", "2025-02", "2025-03"]
    assert r.df["Actual"].iloc[-3:].isna().all() and r.df["Forecast"].notna().all()
    step = r.df["Forecast"].iloc[12] - r.df["Forecast"].iloc[11]
    assert r.df["Forecast"].iloc[13] - r.df["Forecast"].iloc[12] == pytest.approx(step)
    assert "R²" in r.message and "2025-01" in r.message
    r = s.execute("chart forecast total amount by month for next 2 months")[0]
    assert r.kind == "chart" and r.chart["series"] == ["Actual", "Forecast"] and len(r.df) == 14
    r = s.execute("forecast total amount for next 2 months")[0]
    assert len(r.df) == 14

    with pytest.raises(CommandError):
        s.execute("growth of total amount by region")
    with pytest.raises(CommandError):
        s.execute("forecast total amount by year for next 3 months")
    with pytest.raises(CommandError):
        s.execute("correlation region and total amount")


def test_growth_and_forecast_helpers_for_quarters_and_weeks():
    table = pd.DataFrame({"Month": ["2023-01", "2023-02", "2024-01", "2024-02"], "Sales": [100.0, 200.0, 150.0, 100.0]})
    out = growth_table(table, "month", "yoy")
    assert pd.isna(out["Growth (%)"].iloc[0]) and pd.isna(out["Growth (%)"].iloc[1])
    assert out["Growth (%)"].iloc[2] == pytest.approx(50.0) and out["Growth (%)"].iloc[3] == pytest.approx(-50.0)

    q = pd.DataFrame({"Quarter": ["2024-Q1", "2024-Q2", "2024-Q3"], "Sales": [10.0, 15.0, 7.5]})
    oq = growth_table(q, "quarter", "pop")
    assert oq["Growth (%)"].tolist()[1:] == pytest.approx([50.0, -50.0])

    wk = pd.DataFrame({"Week": ["2024-W01", "2024-W02", "2024-W03"], "Sales": [5.0, 10.0, 20.0]})
    ow = growth_table(wk, "week", "pop")
    assert ow["Growth (%)"].tolist()[1:] == pytest.approx([100.0, 100.0])

    # gap month: previous calendar month is missing -> growth stays blank instead of comparing wrong months
    gap = pd.DataFrame({"Month": ["2024-01", "2024-03"], "Sales": [10.0, 30.0]})
    og = growth_table(gap, "month", "pop")
    assert pd.isna(og["Growth (%)"].iloc[1])

    f, info = forecast_table(pd.DataFrame({"Quarter": ["2024-Q1", "2024-Q2", "2024-Q3", "2024-Q4"], "Sales": [10.0, 20.0, 30.0, 40.0]}), "quarter", 2)
    assert f["Quarter"].iloc[-2:].tolist() == ["2025-Q1", "2025-Q2"]
    assert f["Forecast"].iloc[-1] == pytest.approx(60.0)
    assert info["r2"] == pytest.approx(1.0) and info["horizon"] == 2
    fw, iw = forecast_table(pd.DataFrame({"Month": ["2024-01", "2024-02", "2024-03"], "Sales": [10.0, 20.0, 30.0]}), "month", 1)
    assert fw["Month"].iloc[-1] == "2024-04" and fw["Forecast"].iloc[-1] == pytest.approx(40.0)
    fy, _ = forecast_table(pd.DataFrame({"Year": ["2022", "2023", "2024"], "Sales": [10.0, 20.0, 30.0]}), "year", 1)
    assert fy["Year"].iloc[-1] == "2025" and fy["Forecast"].iloc[-1] == pytest.approx(40.0)


# ---------------------------------------------------------------------------
# Fuzzy values, near-duplicate rows, multi-series charts
# ---------------------------------------------------------------------------

def test_fuzzy_similarity_and_value_merging(tmp_path):
    # punctuation / case / word order / digits guard
    assert fz.similarity("Dhaka", " dhaka ") == 1.0
    assert fz.similarity("Premium-Plan", "Plan Premium") == 1.0
    assert fz.similarity("Zone 1", "Zone 2") == 0.0           # different digits -> never merged
    assert fz.similarity("Widget A", "Widgt A") >= 0.85
    assert fz.similarity("Widget A", "Gadget B") < 0.6      # unrelated products stay below the 85% threshold

    p = tmp_path / "cities.csv"
    p.write_text(
        "City,Amount\nDhaka,100\nDhaaka,200\nDhaka,150\nSylhet,300\nSylhett,250\nZone 1,10\nZone 2,20\nSylhet,50\n",
        encoding="utf-8",
    )
    s = DataSession(p, output_dir=tmp_path, relative_base=tmp_path)
    r = s.execute("find fuzzy values")[0]
    assert r.kind == "table" and list(r.df.columns) == ["Column", "Value", "Rows", "Suggested", "Similarity (%)"]
    pairs = set(zip(r.df["Value"], r.df["Suggested"]))
    assert ("Dhaaka", "Dhaka") in pairs and ("Sylhett", "Sylhet") in pairs
    assert not any("Zone" in v for v in r.df["Value"])      # digit guard
    assert "merge fuzzy values" in r.message
    # suggestions are advisory: data is unchanged until merge is requested
    assert "Dhaaka" in set(s.df["City"])

    r = s.execute("find fuzzy values at 99%")[0]
    assert r.kind == "text" and "No fuzzy value duplicates" in r.message

    r = s.execute("merge fuzzy values at 90%")[0]
    assert r.kind == "text" and "Merged 2 value variant(s)" in r.message
    assert "Dhaaka" not in set(s.df["City"]) and set(s.df["City"]) == {"Dhaka", "Sylhet", "Zone 1", "Zone 2"}
    assert int((s.df["City"] == "Dhaka").sum()) == 3 and int((s.df["City"] == "Sylhet").sum()) == 3

    # nothing left to merge; undo brings the variant back
    r = s.execute("merge fuzzy values")[0]
    assert r.kind == "text" and "nothing changed" in r.message
    s.execute("undo")
    assert "Dhaaka" in set(s.df["City"])

    # column filter and threshold validation
    r = s.execute("find fuzzy values in Amount")[0]
    assert r.kind == "text" and "not text" in r.message
    with pytest.raises(CommandError):
        s.execute("find fuzzy values at 10%")
    with pytest.raises(CommandError):
        s.execute("find fuzzy values in NoSuchColumn")

    # parsing: word forms resolved by the fuzzy module (not only by DataSession)
    df = pd.DataFrame({"City": ["Dhaka", "Dhaaka", "Dhaka", "Khulna", "Khulnaa"]})
    work, changes, groups = fz.apply_fuzzy_values(df, columns=["City"], threshold=0.85)
    assert len(groups) == 2 and len(changes) == 2
    assert set(work["City"]) == {"Dhaka", "Khulna"}


def test_find_and_remove_near_duplicate_rows(tmp_path):
    p = tmp_path / "near_dup.csv"
    p.write_text(
        "Name,City,Email,Status,Amount\n"
        "Rahim Uddin,Dhaka,rahim@x.com,Paid,100\n"
        "Rahim Uddin,Dhaka,rahim@x.com,Paid,105\n"
        "Karim Ahmed,Sylhet,karim@x.com,Paid,200\n"
        "Rahim Uddin,Dhaka,rahim@x.com,Paid,120\n",
        encoding="utf-8",
    )
    s = DataSession(p, output_dir=tmp_path, relative_base=tmp_path)
    r = s.execute("find near duplicates")[0]
    assert r.kind == "table" and list(r.df.columns) == ["Row A", "Row B", "Match (%)", "Differs in"]
    assert len(r.df) == 3
    assert r.df[["Row A", "Row B"]].values.tolist() == [[1, 2], [1, 4], [2, 4]]
    assert r.df["Match (%)"].tolist() == [80.0, 80.0, 80.0]
    assert set(r.df["Differs in"]) == {"Amount"}
    assert "3 similar row pair(s)" in r.message

    r = s.execute("find near duplicates at 95%")[0]
    assert r.kind == "text" and "No near-duplicate rows" in r.message

    r = s.execute("remove near duplicates")[0]
    assert r.kind == "table" and list(r.df.columns)[:2] == ["Row", "Name"]
    assert r.df["Row"].tolist() == [2, 4]                 # removed rows (1-based)
    assert "Removed 2 near-duplicate row(s)" in r.message and "kept row 1" in r.message
    assert len(s.df) == 2 and s.df["Amount"].tolist() == [100.0, 200.0]

    s.execute("undo")
    assert len(s.df) == 4
    r = s.execute("remove near duplicates at 95%")[0]
    assert r.kind == "text" and "nothing removed" in r.message and len(s.df) == 4


def test_multi_group_and_pivot_charts(tmp_path):
    s = _session(tmp_path)
    r = s.execute("chart total amount by region and product")[0]
    assert r.kind == "chart" and r.chart["type"] == "column" and r.chart["x"] == "REGION"
    assert set(r.chart["series"]) == {"Basic Plan", "Gadget B", "Premium Plan", "Service C", "Widget A"}
    assert r.df.shape == (6, 6) and r.df.columns[0] == "REGION"
    assert "one series per Product" in r.message

    # flat multi-group table first, then 'chart it' pivots it automatically
    r = s.execute("total amount by region and product")[0]
    assert r.kind == "table" and r.df.shape == (25, 3)
    r = s.execute("chart it")[0]
    assert r.kind == "chart" and r.df.shape == (6, 6) and len(r.chart["series"]) == 5
    assert "pivoted" in r.message

    # direct pivot charts and 'chart it' after a pivot
    r = s.execute("chart pivot total amount by region and product")[0]
    assert r.kind == "chart" and len(r.chart["series"]) == 5 and r.df.shape == (6, 6)
    s.execute("pivot total amount by region and product")
    r = s.execute("chart it")[0]
    assert r.kind == "chart" and r.chart["type"] == "column" and len(r.chart["series"]) == 5

    # pivot keeps blank labels as '(blank)' (not 'nan') and charts them
    r = s.execute("chart bar pivot total amount by region and payment status")[0]
    assert any(c.endswith("(blank)") for c in r.df.columns)
    assert not any(str(c).lower().endswith("nan") for c in r.df.columns)

    # pie charts refuse several series instead of silently plotting only one
    with pytest.raises(CommandError):
        s.execute("pie chart pivot total amount by region and product")

    # multi-value group-by -> multi-series column chart (never an automatic pie)
    r = s.execute("chart total amount and units by region")[0]
    assert r.kind == "chart" and r.chart["type"] == "column"
    assert r.chart["series"] == ["Total Amount", "Total Units"]
    with pytest.raises(CommandError):
        s.execute("pie chart total amount and units by region")

    # single-series auto charts still work as before
    r = s.execute("pie chart total amount by payment status")[0]
    assert r.chart["type"] == "pie"
    # 'chart it' uses the right series for growth / forecast results
    s.execute("growth of total amount by month")
    r = s.execute("chart it")[0]
    assert r.chart["type"] == "line" and r.chart["series"] == ["Growth (%)"]
    s.execute("forecast total amount by month for next 2 months")
    r = s.execute("chart it")[0]
    assert r.chart["series"] == ["Actual", "Forecast"]

    # Excel report gets real multi-series native charts
    out = tmp_path / "charts.xlsx"
    s.save_report(out)
    from openpyxl import load_workbook

    wb = load_workbook(out, data_only=True)
    matches = [n for n in wb.sheetnames if n.startswith("Total Amount by REGION and")]
    assert len(matches) >= 2, wb.sheetnames          # one sheet per chart request, unique names (31-char Excel limit)
    grouped = wb[matches[0]]
    assert len(grouped._charts) == 1
    assert len(grouped._charts[0].ser) == 5
    assert sum(len(wb[n]._charts) for n in matches) >= 2
    # the report summary references the generated result sheets
    summary_text = " ".join(str(c.value) for row in wb["Summary"].iter_rows() for c in row if c.value is not None)
    assert "Total Amount by REGION and Product" in summary_text


# ---------------------------------------------------------------------------
# LLM front-end (mocked - no network or API key needed)
# ---------------------------------------------------------------------------

_LLM_ENV = ("DATABUTLER_LLM_API_KEY", "OPENAI_API_KEY", "GEMINI_API_KEY", "GOOGLE_API_KEY", "GROQ_API_KEY",
            "OPENROUTER_API_KEY", "MISTRAL_API_KEY", "DATABUTLER_LLM_BASE_URL", "OPENAI_BASE_URL",
            "DATABUTLER_LLM_MODEL", "DATABUTLER_AI")


def _clear_llm_env(monkeypatch):
    for k in _LLM_ENV:
        monkeypatch.delenv(k, raising=False)


def test_llm_config_from_env(monkeypatch):
    _clear_llm_env(monkeypatch)
    assert llm.LLMConfig.from_env().configured is False

    monkeypatch.setenv("OPENAI_API_KEY", "sk-test")
    cfg = llm.LLMConfig.from_env()
    assert cfg.configured and cfg.base_url == "https://api.openai.com/v1" and cfg.model == "gpt-4o-mini"

    monkeypatch.delenv("OPENAI_API_KEY")
    monkeypatch.setenv("GEMINI_API_KEY", "g-test")
    cfg = llm.LLMConfig.from_env()
    assert cfg.configured and "generativelanguage.googleapis.com" in cfg.base_url and "gemini" in cfg.model
    monkeypatch.setenv("DATABUTLER_LLM_MODEL", "gemini-2.5-flash")
    assert llm.LLMConfig.from_env().model == "gemini-2.5-flash"

    _clear_llm_env(monkeypatch)
    monkeypatch.setenv("DATABUTLER_LLM_BASE_URL", "http://localhost:11434/v1")
    cfg = llm.LLMConfig.from_env()
    assert cfg.configured and cfg.is_local and cfg.api_key is None

    monkeypatch.setenv("DATABUTLER_LLM_BASE_URL", "https://my-proxy.example.com/v1")
    assert llm.LLMConfig.from_env().configured is False      # cloud endpoint without key -> not configured


def test_llm_plan_parsing_and_schema_prompt(tmp_path):
    cmds, expl = llm.parse_llm_plan('```json\n{"commands": ["total amount by region", "chart it"], "explanation": "Totals."}\n```')
    assert cmds == ["total amount by region", "chart it"] and expl == "Totals."
    cmds, _ = llm.parse_llm_plan('{"commands": "total amount by region; chart it"}')
    assert cmds == ["total amount by region", "chart it"]
    cmds, _ = llm.parse_llm_plan('["share of total amount by region"]')
    assert cmds == ["share of total amount by region"]
    cmds, _ = llm.parse_llm_plan('Answer:\n- total amount by region\n- chart it')
    assert cmds == ["total amount by region", "chart it"]
    with pytest.raises(llm.LLMError):
        llm.parse_llm_plan("   ")

    df = _session(tmp_path).df
    schema = llm.schema_summary(df)
    assert "Table: 118 rows x 8 columns" in schema
    assert '"Total Amount" (number)' in schema and '"Order Date"' in schema and '"REGION" (text)' in schema
    msgs = llm.build_messages("how much did each city sell?", df)
    assert msgs[0]["role"] == "system" and "how much did each city sell?" in msgs[1]["content"]
    assert "Total Amount" in msgs[1]["content"] and "SUPPORTED COMMANDS" in msgs[0]["content"]


def test_llm_translate_and_execute_with_mock_chat(tmp_path):
    s = _session(tmp_path)
    calls: list[list[dict[str, str]]] = []

    def fake_chat(messages):
        calls.append(messages)
        if len(calls) == 1:
            return '{"commands": ["show my profit by city"], "explanation": "wrong"}'
        return '{"commands": ["total Total Amount by REGION", "chart it"], "explanation": "Totals by region with a chart."}'

    results, cmds, expl = llm.execute_with_ai(s, "how much did each region sell?", chat_fn=fake_chat)
    assert cmds == ["total Total Amount by REGION", "chart it"] and expl == "Totals by region with a chart."
    assert len(calls) == 2                                     # first invalid plan was repaired
    assert "failed validation" in calls[1][-1]["content"]
    assert results[0].kind == "table" and len(results[0].df) == 6
    assert results[1].kind == "chart" and results[1].chart
    assert [r.kind for r in s.results] == ["table", "chart"]    # real engine executed the plan

    # a question the deterministic parser does NOT understand
    with pytest.raises(CommandError):
        s.execute("how much did each region sell?")

    # translation that never becomes valid raises LLMError after the repair attempt
    bad_calls = {"n": 0}

    def always_bad(messages):
        bad_calls["n"] += 1
        return '{"commands": ["show my profit by city"]}'

    with pytest.raises(llm.LLMError):
        llm.translate_to_commands("how much did each region sell?", s.df, chat_fn=always_bad, max_repair=1)
    assert bad_calls["n"] == 2


def test_llm_http_path_with_local_server(tmp_path, monkeypatch):
    _clear_llm_env(monkeypatch)
    state = {"reply": {"commands": ["share of Total Amount by Product"], "explanation": "Share."}, "status": 200, "requests": []}

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, *args):
            pass

        def do_POST(self):
            n = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(n))
            state["requests"].append({"path": self.path, "body": body, "auth": self.headers.get("Authorization")})
            if state["status"] != 200:
                out = json.dumps({"error": {"message": "bad key"}}).encode()
                self.send_response(state["status"])
            else:
                out = json.dumps({"choices": [{"message": {"content": json.dumps(state["reply"])}}]}).encode()
                self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(out)))
            self.end_headers()
            self.wfile.write(out)

    server = HTTPServer(("127.0.0.1", 0), Handler)
    port = server.server_address[1]
    threading.Thread(target=server.serve_forever, daemon=True).start()
    try:
        monkeypatch.setenv("DATABUTLER_LLM_BASE_URL", f"http://127.0.0.1:{port}/v1")
        monkeypatch.setenv("DATABUTLER_LLM_MODEL", "test-model")
        s = _session(tmp_path)
        results, cmds, expl = llm.execute_with_ai(s, "which product contributes the most to sales?")
        assert cmds == ["share of Total Amount by Product"] and results[0].kind == "table"
        assert "Share (%)" in results[0].df.columns
        req = state["requests"][0]
        assert req["path"] == "/v1/chat/completions" and req["body"]["model"] == "test-model"
        assert req["auth"] is None                                  # local endpoint -> no key sent

        state["status"] = 401
        with pytest.raises(llm.LLMError) as err:
            llm.translate_to_commands("anything", s.df)
        assert "HTTP 401" in str(err.value)
    finally:
        server.shutdown()


def test_cli_ai_fallback(tmp_path, monkeypatch, capsys):
    _clear_llm_env(monkeypatch)
    s = _session(tmp_path)
    question = "how much money did every region make?"
    with pytest.raises(CommandError):
        cli._ask_with_ai(s, question, use_ai=False)

    monkeypatch.setenv("DATABUTLER_LLM_BASE_URL", "http://localhost:9/v1")   # configured but unreachable
    with pytest.raises(CommandError) as err:
        cli._ask_with_ai(s, question, use_ai=True)
    assert "AI assist" in str(err.value)

    _clear_llm_env(monkeypatch)
    with pytest.raises(CommandError) as err:
        cli._ask_with_ai(s, question, use_ai=True)
    assert "no LLM is configured" in str(err.value)

    cfg = llm.LLMConfig(api_key="x", base_url="https://example.invalid/v1", model="m")
    monkeypatch.setattr(llm.LLMConfig, "from_env", classmethod(lambda cls: cfg))
    monkeypatch.setattr(llm, "execute_with_ai", lambda session, text, config=None, chat_fn=None: (
        session.execute("total Total Amount by REGION"), ["total Total Amount by REGION"], "Totals by region."
    ))
    results, ai_info = cli._ask_with_ai(s, question, use_ai=True)
    assert ai_info == (["total Total Amount by REGION"], "Totals by region.") and len(results) == 1
    cli._print_ai_note(None, ai_info)
    assert "AI translated your question into: total Total Amount by REGION" in capsys.readouterr().out


# ---------------------------------------------------------------------------
# Folder watcher ("drop a file in this folder and get a report")
# ---------------------------------------------------------------------------

def test_watch_inbox_processing(tmp_path):
    inbox = tmp_path / "inbox"
    inbox.mkdir()
    shutil.copy(SAMPLE_CSV, inbox / "orders.csv")
    shutil.copy(SAMPLE_XLSX, inbox / "sales.xlsx")
    (inbox / "broken.xlsx").write_text("this is not a real workbook", encoding="utf-8")
    (inbox / "readme.txt").write_text("just some notes, not a data table", encoding="utf-8")
    (inbox / "ignore.pdf").write_bytes(b"%PDF-1.4")

    first = watch_mod.process_inbox(inbox)
    by_name = {r.source.name: r for r in first}
    assert set(by_name) == {"orders.csv", "sales.xlsx", "broken.xlsx", "readme.txt"}
    assert by_name["orders.csv"].status == "ok" and by_name["orders.csv"].report.name == "orders_report.xlsx"
    assert by_name["sales.xlsx"].status == "ok" and by_name["sales.xlsx"].report.exists()
    assert len(by_name["sales.xlsx"].analyses) >= 2
    assert by_name["broken.xlsx"].status == "error" and "zip" in by_name["broken.xlsx"].message.lower() or "workbook" in by_name["broken.xlsx"].message.lower()
    assert by_name["readme.txt"].status == "error" and "No data table" in by_name["readme.txt"].message

    reports = inbox / "_reports"
    assert sorted(p.name for p in reports.iterdir()) == ["orders_report.xlsx", "sales_report.xlsx"]
    processed = inbox / "_processed"
    assert sorted(p.name for p in processed.iterdir()) == ["orders.csv", "sales.xlsx"]
    failed = inbox / "_failed"
    assert (failed / "broken.xlsx").exists() and (failed / "broken_ERROR.txt").exists()
    assert (failed / "readme_ERROR.txt").exists()
    assert (inbox / "ignore.pdf").exists()                     # unsupported files are left alone

    # the automatic report contains the default analyses and native charts
    from openpyxl import load_workbook

    wb = load_workbook(reports / "sales_report.xlsx", data_only=True)
    assert wb.sheetnames[:2] == ["Summary", "Cleaned Data"]
    assert len(wb.sheetnames) >= 5
    charts = sum(len(ws._charts) for ws in wb.worksheets)
    assert charts >= 2
    summary_text = " ".join(str(c.value) for row in wb["Summary"].iter_rows() for c in row if c.value is not None)
    assert "Answers & results" in summary_text and "chart Total Amount by" in summary_text

    # second pass: nothing new to do
    assert watch_mod.process_inbox(inbox) == []


def test_watch_keep_originals_and_watch_once(tmp_path, capsys):
    inbox = tmp_path / "inbox"
    inbox.mkdir()
    shutil.copy(SAMPLE_CSV, inbox / "orders.csv")
    out = tmp_path / "reports_out"

    lines: list[str] = []
    done = watch_mod.watch_folder(inbox, out, archive_dir=tmp_path / "archive", once=True, move_processed=False, printer=lines.append)
    assert len(done) == 1 and done[0].status == "ok" and (inbox / "orders.csv").exists()
    assert (out / "orders_report.xlsx").exists()
    assert any("[OK] orders.csv" in ln for ln in lines)

    # with --keep the original stays, so a second pass creates a timestamped report instead of overwriting
    done2 = watch_mod.watch_folder(inbox, out, archive_dir=tmp_path / "archive", once=True, move_processed=False, printer=lambda m: None)
    assert len(done2) == 1 and done2[0].report != done[0].report and done2[0].report.exists()

    # empty inbox reports "No new files found."
    empty = tmp_path / "empty_inbox"
    empty.mkdir()
    msgs: list[str] = []
    assert watch_mod.watch_folder(empty, once=True, printer=msgs.append) == []
    assert any("No new files found" in m for m in msgs)

    # default analyses list is sensible for the demo workbook
    s = _session(tmp_path)
    cmds = watch_mod.default_analyses(s.df)
    assert len(cmds) >= 3 and any(c.startswith("chart ") for c in cmds)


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


def test_big_mode_lookups_columns_and_analytics(tmp_path, big_csv, monkeypatch):
    path, n = big_csv
    monkeypatch.setattr(bigdata, "BIG_CHUNK_ROWS", 3000)
    monkeypatch.setattr(bigdata, "BIG_SAMPLE_ROWS", 900)
    out = tmp_path / "out"
    out.mkdir(exist_ok=True)
    (out / "managers.csv").write_text(
        "Product,Manager,Unit Cost,Category\nWidget A,Asha,280,Hardware\nGadget B,Bashar,760,Hardware\n", encoding="utf-8"
    )
    s = DataSession(path, force_big=True, output_dir=out, relative_base=out)
    p = DataSession(path, force_big=False, output_dir=out, relative_base=out)

    def both(cmd):
        return s.execute(cmd)[0], p.execute(cmd)[0]

    def same_table(a: pd.DataFrame, b: pd.DataFrame, keys: list[str], *, atol: float = 1e-6):
        a = a.sort_values(keys).reset_index(drop=True)
        b = b.sort_values(keys).reset_index(drop=True)
        assert a.shape == b.shape, (a.shape, b.shape)
        for c in a.columns:
            if pd.api.types.is_numeric_dtype(a[c]) and pd.api.types.is_numeric_dtype(b[c]):
                assert np.allclose(a[c].astype(float), b[c].astype(float), equal_nan=True, atol=atol), c
            else:
                assert a[c].astype(str).tolist() == b[c].astype(str).tolist(), c

    # --- lookup adds new columns; comparison defaults are tidy
    rb, rp = both("lookup Manager, Unit Cost, Category from managers.csv by product")
    assert "added Manager, Unit Cost, Category" in rb.message
    assert "Matched 9,000 of 9,000" in rb.message and rb.message == rp.message
    rb, rp = both("total amount by Manager")
    assert {"Asha", "Bashar"} <= set(rb.df["Manager"]) and len(rb.df) == 2   # the fixture has 2 products
    same_table(rb.df, rp.df, ["Manager"])
    rb, rp = both("add column Line Cost = units * Unit Cost")
    rb, rp = both("total Line Cost by Category")
    same_table(rb.df, rp.df, ["Category"])
    assert set(rb.df["Category"]) == {"Hardware"}
    rb, rp = both("join with managers.csv on product")
    assert "Nothing new to add" in rb.message

    # --- conditional column (SQL CASE) matches pandas
    rb, rp = both("add column Segment = if amount > 50000 then High else Low")
    assert "matched the condition" in rb.message
    rb, rp = both("total amount by Segment")
    same_table(rb.df, rp.df, ["Segment"])

    # --- share column and share table
    both("add column Share = percentage of amount by region")
    rb, rp = both("total Share by region")
    same_table(rb.df, rp.df, ["region"], atol=0.05)
    assert np.allclose(rb.df["Total Share"].astype(float), 100.0, atol=0.05)
    rb, rp = both("share of amount by region")
    same_table(rb.df, rp.df, ["region"], atol=0.021)

    # --- running total column ordered by date
    both("add column Cum = running total of amount by order_date")
    big_max = float(s.engine.query(f"SELECT MAX(Cum) AS m FROM {s.engine.current}")["m"].iloc[0])
    assert big_max == pytest.approx(p.df["Cum"].max())
    assert big_max == pytest.approx(float(p.df["amount"].sum()))

    # --- rank column and in-place round
    rb, rp = both("add column Amt Rank = rank by amount")
    rb, rp = both("total amount where Amt Rank = 1")
    assert rb.value == pytest.approx(rp.value)
    rb, rp = both("rank by amount")
    assert "Added column 'Rank'" in rb.message
    rb, rp = both("round amount to 0")
    rb, rp = both("total amount by region")
    same_table(rb.df, rp.df, ["region"], atol=1e-6)

    # --- growth / running total / forecast / correlation
    rb, rp = both("growth of amount by month")
    same_table(rb.df, rp.df, ["Month"])
    assert list(rb.df.columns) == ["Month", "Total amount", "Previous", "Growth (%)"]
    rb, rp = both("running total of amount by month")
    same_table(rb.df, rp.df, ["Month"])
    rb, rp = both("forecast amount by month for next 3 months")
    assert rb.df["Month"].tolist() == rp.df["Month"].tolist() and len(rb.df) == len(rp.df) > 5
    assert rb.df["Actual"].iloc[-3:].isna().all() and rb.df["Forecast"].notna().all()
    assert np.allclose(rb.df["Actual"].astype(float), rp.df["Actual"].astype(float), equal_nan=True)
    assert np.allclose(rb.df["Forecast"].astype(float), rp.df["Forecast"].astype(float), equal_nan=True)
    rb, rp = both("correlation units and amount")
    assert rb.kind == "scalar" and rb.value == pytest.approx(rp.value, abs=1e-6)
    rb, rp = both("yoy growth of amount by month")
    same_table(rb.df, rp.df, ["Month"])

    # chart attachment on the new result types
    r = s.execute("chart growth of amount by month")[0]
    assert r.kind == "chart" and r.chart["series"] == ["Growth (%)"]
    r = s.execute("chart forecast amount by month for next 2 months")[0]
    assert r.kind == "chart" and r.chart["series"] == ["Actual", "Forecast"]
    r = s.execute("chart share of amount by region")[0]
    assert r.kind == "chart" and r.chart["series"] == ["Share (%)"]


def test_big_mode_fuzzy_values_and_multi_group_charts(tmp_path, monkeypatch):
    monkeypatch.setattr(bigdata, "BIG_CHUNK_ROWS", 60)
    monkeypatch.setattr(bigdata, "BIG_SAMPLE_ROWS", 40)
    p = tmp_path / "big_fuzzy.csv"
    lines = ["Product,Region,Amount"]
    for i in range(150):
        prod = "Widget A" if i % 2 == 0 else "Widgt A"
        reg = "Dhaka" if i % 3 else "Sylhet"
        lines.append(f"{prod},{reg},{10 + i}")
    p.write_text("\n".join(lines) + "\n", encoding="utf-8")
    out = tmp_path / "out"
    out.mkdir()
    s = DataSession(p, force_big=True, output_dir=out, relative_base=out)
    ps = DataSession(p, force_big=False, output_dir=out, relative_base=out)
    assert s.big and s.active.report.rows_after == 150

    # multi-series charts from multi-column group-by / pivot (before merging the typo)
    rb = s.execute("chart total Amount by region and product")[0]
    rp = ps.execute("chart total Amount by region and product")[0]
    assert rb.kind == "chart" and rb.chart["type"] == "column" and rb.chart["x"] == "Region"
    assert rb.chart["series"] == rp.chart["series"] and set(rb.chart["series"]) == {"Widgt A", "Widget A"}
    assert rb.df.shape == rp.df.shape == (2, 3)
    rb2 = s.execute("chart pivot total Amount by region and product")[0]
    assert rb2.kind == "chart" and len(rb2.df.columns) == 3 and len(rb2.chart["series"]) == 2
    s.execute("pivot total Amount by region and product")
    rb3 = s.execute("chart it")[0]
    assert rb3.kind == "chart" and len(rb3.chart["series"]) == 2

    # fuzzy value suggestions work on the big-file SQL engine and match pandas
    rb, rp = s.execute("find fuzzy values")[0], ps.execute("find fuzzy values")[0]
    assert rb.kind == "table" == rp.kind
    assert set(zip(rb.df["Value"], rb.df["Suggested"])) == {("Widgt A", "Widget A")}
    assert rb.df.iloc[0]["Rows"] == 75 and rb.df.iloc[0]["Suggested"] == "Widget A"
    assert rb.df.sort_values("Value").reset_index(drop=True)["Rows"].tolist() == rp.df.sort_values("Value").reset_index(drop=True)["Rows"].tolist()

    rb, rp = s.execute("merge fuzzy values in product")[0], ps.execute("merge fuzzy values in product")[0]
    assert "Merged 1 value variant(s)" in rb.message and "Merged 1 value variant(s)" in rp.message
    rb, rp = s.execute("count by product")[0], ps.execute("count by product")[0]
    assert rb.df.set_index("Product")["Count"].to_dict() == {"Widget A": 150}
    assert rb.df.set_index("Product")["Count"].to_dict() == rp.df.set_index("Product")["Count"].to_dict()
    assert s.execute("find fuzzy values")[0].kind == "text"

    # near-duplicate row detection is explicitly not available in big-file mode
    with pytest.raises(CommandError) as err:
        s.execute("find near duplicates")
    assert "not available in big-file mode" in str(err.value)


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

def test_streamlit_ui_smoke(monkeypatch):
    _clear_llm_env(monkeypatch)   # keep the UI test deterministic: AI assist stays off (no LLM configured)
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
    # no dead-end red error: a friendly reply with the data summary + suggestions instead
    assert not any("Error:" in e.value for e in at.error)
    assert any("quick summary" in m.value for m in at.markdown)
    assert any("Data summary" in m.value for m in at.markdown)
    at.chat_input[0].set_value("summary").run()
    assert not at.exception
    at.chat_input[0].set_value("how many culm have?").run()
    assert not at.exception
    assert any("Column count" in m.label and m.value == "9" for m in at.metric)   # 8 cleaned columns + Net
    err_count = len(at.error)
    at.chat_input[0].set_value("arrange it by date").run()
    assert not at.exception
    assert len(at.error) == err_count
    assert any("Sorted by Order Date ascending" in m.value for m in at.markdown)
    assert len(at.get("download_button")) == 1

    # pasting a whole help line (command + description) must work - not fail as a filter/column error
    err_count = len(at.error)
    at.chat_input[0].set_value("summary overview, column types and auto insights").run()
    assert not at.exception
    assert any("Data summary" in m.value for m in at.markdown)
    at.chat_input[0].set_value("show columns list columns with their detected types").run()
    assert not at.exception
    assert len(at.error) == err_count                        # no new error box

    # point & click builder writes and runs the command for you
    at3 = AppTest.from_file(str(ROOT / "databutler" / "ui.py"), default_timeout=120)
    at3.run()
    at3.button(key="btn_demo").click().run()
    goal = [s for s in at3.selectbox if str(s.key).startswith("guide_goal_")][0]
    goal.select([o for o in goal.options if "Calculate & compare" in o][0]).run()
    [s for s in at3.selectbox if str(s.key).startswith("guide_measure_")][0].select("Total Amount").run()
    [s for s in at3.multiselect if str(s.key).startswith("guide_groups_")][0].select("REGION").run()
    run_btn = [b for b in at3.button if str(b.key).startswith("guide_run_")][0]
    assert not run_btn.disabled
    run_btn.click().run()
    assert not at3.exception
    assert any("Total Amount by REGION" in m.value for m in at3.markdown)
    # and the same via the click-to-run suggestion buttons
    assert any(str(b.key).startswith("sug_") for b in at3.button) is False   # suggestions hide after first answer

    # Excel-like math from the dropdown: multiply Units × Unit Price (BDT) -> new column
    atm = AppTest.from_file(str(ROOT / "databutler" / "ui.py"), default_timeout=120)
    atm.run()
    atm.button(key="btn_demo").click().run()
    mg = [s for s in atm.selectbox if str(s.key).startswith("guide_goal_")][0]
    mg.select([o for o in mg.options if "Math column" in o][0]).run()
    mop = [s for s in atm.selectbox if str(s.key).startswith("guide_math_op_")][0]
    mop.select([o for o in mop.options if "Multiply" in o][0]).run()
    [s for s in atm.selectbox if str(s.key).startswith("guide_math_First_col_")][0].select("Units").run()
    [s for s in atm.selectbox if str(s.key).startswith("guide_math_Second_col_")][0].select("Unit Price (BDT)").run()
    mrun = [b for b in atm.button if str(b.key).startswith("guide_run_")][0]
    assert not mrun.disabled
    mrun.click().run()
    assert not atm.exception
    msess = atm.session_state["session"]
    assert "Units * Unit Price (BDT)" in msess.df.columns
    assert msess.df["Units * Unit Price (BDT)"].iloc[0] == pytest.approx(
        msess.df["Units"].iloc[0] * msess.df["Unit Price (BDT)"].iloc[0]
    )
    assert not atm.error

    at4 = AppTest.from_file(str(ROOT / "databutler" / "ui.py"), default_timeout=120)
    at4.run()
    at4.button(key="btn_demo").click().run()
    sug_buttons = [b for b in at4.button if str(b.key).startswith("sug_")]
    assert len(sug_buttons) >= 4
    sug_buttons[0].click().run()
    assert not at4.exception
    assert any("Data summary" in m.value for m in at4.markdown)

    # a failed upload must not leave the previous file's dashboard on screen
    at2 = AppTest.from_file(str(ROOT / "databutler" / "ui.py"), default_timeout=120)
    at2.run()
    at2.session_state["load_error"] = "Could not read 'broken.csv': boom"
    at2.run()
    assert not at2.exception
    assert at2.session_state["session"] is None
    assert any("Could not read 'broken.csv'" in e.value for e in at2.error)
    assert len(at2.metric) == 0                             # no stale demo metrics


# ---------------------------------------------------------------------------
# Regression tests: plain text must never be mistaken for a filter condition,
# every help example must work, and suggestions must always be executable
# ---------------------------------------------------------------------------

def test_condition_operators_need_word_boundaries():
    # these contain "in"/"is" inside words - they are sentences, not conditions
    for phrase in [
        "summary overview, column types and auto insights",
        "show columns list columns with their detected types",
        "list of cities",
        "profit margin analysis",
        "admin",
        "business",
    ]:
        assert not _COND_RE.match(phrase), phrase

    # real conditions still parse, with or without spaces around symbols
    for text, expected in [
        ("region = Dhaka", "="), ("sales>1000", ">"), ("sales >= 1000", ">="),
        ("name contains an", "contains"), ("status is not empty", "is not empty"),
        ("city is not Dhaka", "is not"), ("category in [A, B]", "in"),
        ("notes doesn't contain test", "doesn't contain"), ("day starts with 2024", "starts with"),
        ("check-in = yes", "="), ("region is null", "is null"), ("qty != 0", "!="),
    ]:
        m = _COND_RE.match(text)
        assert m is not None and _cond_op(m) == expected, text

    df = pd.DataFrame({"Region": ["Dhaka", "Sylhet"], "Sales": [10.0, 20.0]})
    assert parse_command("Region = Dhaka", df).action == "filter"
    assert parse_command("Sales > 5", df).action == "filter"
    for sentence in ["this is not a command", "what is the weather", "show me the weather forecast"]:
        with pytest.raises(ParseError):
            parse_command(sentence, df)


def _help_parse_df() -> pd.DataFrame:
    return pd.DataFrame({
        "Order Date": pd.to_datetime(["2024-01-05", "2024-02-05", "2024-03-05"]),
        "Delivery Date": pd.to_datetime(["2024-01-07", "2024-02-07", "2024-03-07"]),
        "Region": ["Dhaka", "Sylhet", "Dhaka"],
        "City": ["Dhaka", "Sylhet", "Dhaka"],
        "Category": ["Hardware", "Services", "Hardware"],
        "Product ID": ["P1", "P2", "P1"],
        "Product": ["Widget A", "Gadget B", "Widget A"],
        "Customer ID": ["C1", "C2", "C3"],
        "Customer": ["Alice", "Bob", "Cara"],
        "Full Name": ["Alice Khan", "Bob Rahman", "Cara Ali"],
        "First": ["Alice", "Bob", "Cara"],
        "Last": ["Khan", "Rahman", "Ali"],
        "Units": [2.0, 5.0, 3.0],
        "Unit Price": [10.0, 20.0, 30.0],
        "Sales": [5000.0, 9000.0, 7000.0],
        "Cost": [2000.0, 3000.0, 2500.0],
        "Profit": [3000.0, 6000.0, 4500.0],
        "Notes": ["a", "b", "c"],
        "Payment Status": ["Paid", "Pending", "Paid"],
    })


def test_every_help_line_and_description_is_recognised():
    """The web UI shows command + description; pasting the whole line must mean the same command."""
    from databutler.commands import HELP_ALIASES, _norm_help

    df = _help_parse_df()
    checked = 0
    for _icon, _title, items in HELP_SECTIONS:
        for cmd, desc in items:
            expected = parse_command(cmd, df)          # every help example itself must parse
            if desc and "|" not in cmd:
                pasted = f"{cmd} {desc}"
                assert _norm_help(pasted) in HELP_ALIASES, pasted
                got = parse_command(pasted, df)
                assert got.action == expected.action, pasted
                assert got.chart == expected.chart, pasted
                assert set(got.args) == set(expected.args), pasted
                checked += 1
    assert checked >= 25

    # spacing / case / trailing full stop from copy-paste are tolerated
    sample = "  Summary   Overview, column types and auto insights. "
    got = parse_command(sample, df)
    assert got.action == "summary"


def _single_month_export(tmp_path: Path) -> Path:
    p = tmp_path / "public_benchmark.csv"
    p.write_text(
        "measured_utc,algorithm_category,mean_runtime_ms,feasibility_rate_pct\n"
        "2026-12-06 13:12:40+00:00,Sorting,12.5,80\n"
        "2026-12-08 09:20:00+00:00,Sorting,10.0,85\n"
        "2026-12-10 11:00:00+00:00,Graph,21.0,70\n"
        "2026-12-15 08:00:00+00:00,Graph,19.5,75\n"
        "2026-12-20 14:30:00+00:00,Search,7.5,90\n"
        "2026-12-28 16:45:00+00:00,Search,6.0,95\n",
        encoding="utf-8",
    )
    return p


def test_pasted_help_lines_execute_on_single_month_csv(tmp_path):
    src = _single_month_export(tmp_path)
    s = DataSession(src, output_dir=tmp_path, relative_base=tmp_path)
    assert "measured_utc" in s.df.columns and str(s.df["measured_utc"].dtype) == "datetime64[ns]"

    r = s.execute("summary overview, column types and auto insights")[0]
    assert r.kind == "summary"
    r = s.execute("show columns list columns with their detected types")[0]
    assert r.kind == "text" and "measured_utc" in r.message

    s2 = DataSession(src, output_dir=tmp_path, relative_base=tmp_path)
    r = s2.execute("  Summary   Overview, column types and auto insights. ")[0]
    assert r.kind == "summary"
    with pytest.raises(ParseError) as excinfo:
        s2.execute("show me the weather forecast")
    assert "couldn't find a column" not in str(excinfo.value).lower()


def test_how_many_columns_and_typo_tolerant_counts(tmp_path):
    src = _single_month_export(tmp_path)
    s = DataSession(src, output_dir=tmp_path, relative_base=tmp_path)
    assert len(s.df.columns) == 4 and len(s.df) == 6

    column_questions = [
        "how many columns", "how many columns?", "how many columns are there?",
        "how many columns does the table have", "how many columns does my file have",
        "how many columns in the data", "column count", "count columns", "number of columns",
        "total of columns", "how many fields", "how many colums are there",
        "how many culm have?", "how many culms", "how many colunms does it have",
    ]
    for text in column_questions:
        r = s.execute(text)[0]
        assert r.kind == "scalar" and r.title == "Column count" and r.value == 4.0, text
        assert "4 columns" in r.message and "6 rows" in r.message

    for text in ["how many rows", "how many recods are there", "row count", "count records"]:
        r = s.execute(text)[0]
        assert r.kind == "scalar" and r.value == 6.0, text

    # ordinary questions are not turned into counts
    for text in ["how many values", "how many people are there", "how many cells"]:
        with pytest.raises(ParseError):
            s.execute(text)

    # big-file SQL mode answers the same question
    big_out = tmp_path / "big_cols"; big_out.mkdir()
    sb = DataSession(src, force_big=True, output_dir=big_out, relative_base=tmp_path)
    r = sb.execute("how many culm have?")[0]
    assert r.kind == "scalar" and r.title == "Column count" and r.value == 4.0
    assert "4 columns" in r.message and "6 rows" in r.message


def test_arrange_and_sort_phrases_with_date_alias(tmp_path):
    src = _single_month_export(tmp_path)
    asc_phrases = [
        "arrange it by date", "arrange by date", "sort by date", "sort it by date",
        "organize data by date", "organise it by date", "order by date", "arrange data by date",
        "sort by date asc", "arrange by date oldest first", "arrange it by date oldest to newest",
        "arrange it chronologically", "sort ascending by date",
    ]
    for text in asc_phrases:
        s = DataSession(src, output_dir=tmp_path, relative_base=tmp_path)
        r = s.execute(text)[0]
        assert r.title == "Sorted by measured_utc ascending", text
        assert s.df["measured_utc"].is_monotonic_increasing, text
        assert s.df["measured_utc"].iloc[0] == pd.Timestamp("2026-12-06 13:12:40"), text

    desc_phrases = [
        "arrange it by date newest first", "arrange by date newest to oldest", "sort by date desc",
        "arrange by date reverse", "arrange it latest first", "sort descending by date",
        "arrange descending by date", "order by date descending",
    ]
    for text in desc_phrases:
        s = DataSession(src, output_dir=tmp_path, relative_base=tmp_path)
        r = s.execute(text)[0]
        assert r.title == "Sorted by measured_utc descending", text
        assert s.df["measured_utc"].is_monotonic_decreasing, text
        assert s.df["measured_utc"].iloc[0] == pd.Timestamp("2026-12-28 16:45:00"), text

    # sorting a real column keeps the existing defaults (numbers: biggest first when no direction)
    s = DataSession(src, output_dir=tmp_path, relative_base=tmp_path)
    s.execute("sort by mean_runtime_ms")
    assert s.df["mean_runtime_ms"].is_monotonic_decreasing
    s = DataSession(src, output_dir=tmp_path, relative_base=tmp_path)
    s.execute("sort by mean_runtime_ms asc")
    assert s.df["mean_runtime_ms"].is_monotonic_increasing

    # a file without dates explains what to do instead of a confusing column error
    plain = tmp_path / "no_dates.csv"
    plain.write_text("Name,Score\nA,1\nB,3\n", encoding="utf-8")
    sp = DataSession(plain, output_dir=tmp_path, relative_base=tmp_path)
    with pytest.raises(ParseError) as excinfo:
        sp.execute("arrange it by date")
    assert "no date column" in str(excinfo.value).lower()
    assert "couldn't find a column matching" not in str(excinfo.value).lower()

    # big-file SQL mode sorts the same way
    big_out = tmp_path / "big_sort"; big_out.mkdir()
    sb = DataSession(src, force_big=True, output_dir=big_out, relative_base=tmp_path)
    r = sb.execute("arrange it by date newest first")[0]
    assert "measured_utc descending" in r.title
    assert r.df["measured_utc"].is_monotonic_decreasing
    r = sb.execute("arrange it by date")[0]
    assert "measured_utc ascending" in r.title
    assert r.df["measured_utc"].is_monotonic_increasing


def test_every_guided_builder_command_executes(tmp_path):
    """Every dropdown action builds a real command that runs successfully on the demo workbook."""
    def fresh():
        return DataSession(SAMPLE_XLSX, output_dir=tmp_path, relative_base=ROOT / "examples")

    cmds = [
        # look
        gd.summary(), gd.columns_list(), gd.count_rows(), gd.count_columns(),
        gd.preview(5), gd.preview(5, tail=True), gd.undo(), gd.clear_results(),
        # calculate & compare
        gd.aggregate("sum", "Total Amount", [gd.q("REGION")]),
        gd.aggregate("mean", "Total Amount", [gd.q("Product"), gd.q("Payment Status")]),
        gd.aggregate("count", None, [gd.q("REGION")]),
        gd.aggregate("count", "Total Amount", [gd.q("REGION")]),
        gd.aggregate("median", "Total Amount", ["month"]),
        gd.aggregate("std", "Total Amount", [gd.q("REGION")]),
        gd.aggregate("sum", "Total Amount", [gd.q("REGION")], where='Region = "Dhaka"'),
        gd.all_columns(), gd.all_columns("mean"), gd.all_rows(), gd.all_rows("max"),
        gd.best_seller(), gd.best_seller("Product", "Units"), gd.best_seller(None, "Total Amount"),
        gd.pivot("sum", "Total Amount", gd.q("REGION"), gd.q("Product")),
        gd.pivot("mean", "Unit Price (BDT)", gd.q("Product"), "month"),
        gd.correlation("Units", "Total Amount"),
        # charts
        gd.chart("auto", "sum", "Total Amount", gd.q("REGION")),
        gd.chart("bar", "sum", "Total Amount", gd.q("REGION")),
        gd.chart("column", "mean", "Total Amount", gd.q("REGION")),
        gd.chart("line", "sum", "Total Amount", "month"),
        gd.chart("pie", "sum", "Total Amount", gd.q("REGION")),
        gd.chart("doughnut", "sum", "Total Amount", gd.q("REGION")),
        gd.chart("area", "sum", "Total Amount", "month"),
        gd.scatter("Total Amount", "Units"), gd.histogram("Total Amount"),
        # sort / top
        gd.sort("Order Date", "asc"), gd.sort("Total Amount", "desc"),
        gd.top_rows(5, "Total Amount"), gd.top_rows(5, "Total Amount", "asc"),
        gd.top_groups(5, gd.q("Customer Name"), "Total Amount"),
        gd.top_groups(3, gd.q("Product"), "Total Amount", "mean", "asc"),
        gd.top_groups(5, "month", "Total Amount"),
        # filter / missing
        gd.filter_rows(gd.q("REGION"), "=", "Dhaka"),
        gd.filter_rows(gd.q("Product"), "contains", "Widget"),
        gd.filter_rows(gd.q("Total Amount"), ">", "50000"),
        gd.filter_rows(gd.q("REGION"), "in", "Dhaka, Sylhet"),
        gd.filter_rows(gd.q("REGION"), "not in", "Dhaka, Sylhet"),
        gd.filter_rows(gd.q("Payment Status"), "is not empty"),
        gd.filter_rows("month", "=", "2024-03"),
        gd.drop_missing(), gd.drop_missing(["Units", "Payment Status"]),
        # time
        gd.growth("Total Amount", "month"), gd.growth("Total Amount", "month", yoy=True),
        gd.running_total("Total Amount", "month"),
        gd.share("Total Amount", gd.q("REGION")),
        gd.forecast("Total Amount", "month", 3),
        # math
        gd.math_column("New1", ("col", "Units"), "*", ("col", "Unit Price (BDT)")),
        gd.math_column("New2", ("col", "Total Amount"), "+", ("num", 100)),
        gd.math_column(None, ("col", "Total Amount"), "-", ("col", "Units")),
        gd.math_column("New3", ("num", 100), "/", ("col", "Units")),
        gd.if_column("Big", "Total Amount", ">", "50000", "High", "Low"),
        gd.if_column(None, "REGION", "=", "Dhaka", "Yes", "No"),
        gd.days_between("Days", "Order Date", "Order Date"),
        # clean
        gd.dedupe(), gd.dedupe(["Customer Name"]),
        gd.fill_missing(["Units"], "median"), gd.fill_missing([], "auto"),
        gd.replace_values("Dhaka", "DHAKA", "REGION"), gd.replace_values("Widget A", "Widget A+", None),
        gd.round_column("Total Amount", 0), gd.round_column("Unit Price (BDT)", 2),
        gd.convert_column("Units", "number"), gd.convert_column("Payment Status", "text"),
        gd.fuzzy_values(), gd.fuzzy_values(["Product"], apply=True),
        gd.near_duplicates(), gd.near_duplicates(remove=True),
        # columns
        gd.rename_column("Payment Status", "Status"),
        gd.keep_columns(["REGION", "Total Amount"]),
        gd.drop_columns(["Customer Name", "Payment Status"]),
        gd.split_column("Customer Name", "space", ["First", "Last"]),
        gd.merge_columns(["REGION", "Product"], "dash", "RegionProduct"),
        gd.rank_column("Total Amount", "desc"), gd.rank_column("Total Amount", "asc"),
        # join
        gd.join_file("sample_product_costs.csv", "Product"),
        gd.join_file("sample_product_costs.csv", "Product", "inner"),
    ]
    for cmd in cmds:
        s = fresh()
        try:
            results = s.execute(cmd)
        except Exception as exc:  # pragma: no cover
            pytest.fail(f"guided command failed: {cmd!r} -> {type(exc).__name__}: {exc}")
        assert results, cmd


def test_natural_math_commands_create_correct_columns(tmp_path):
    src = SAMPLE_XLSX
    out = tmp_path
    plus_cases = [
        ("multiply Units by Unit Price (BDT) as Line Total", "Line Total", lambda d: d["Units"] * d["Unit Price (BDT)"]),
        ("Units * 2 as DoubleUnits", "DoubleUnits", lambda d: d["Units"] * 2),
        ("Units × 2 as DoubleUnits2", "DoubleUnits2", lambda d: d["Units"] * 2),
        ("add Units and Total Amount as Sum1", "Sum1", lambda d: d["Units"] + d["Total Amount"]),
        ("add 100 to Total Amount as Plus100", "Plus100", lambda d: d["Total Amount"] + 100),
        ("Total Amount plus Units as Plus2", "Plus2", lambda d: d["Total Amount"] + d["Units"]),
        ("Total Amount + Units as Plus3", "Plus3", lambda d: d["Total Amount"] + d["Units"]),
        ("subtract Units from Total Amount as Diff1", "Diff1", lambda d: d["Total Amount"] - d["Units"]),
        ("Total Amount minus Units as Diff2", "Diff2", lambda d: d["Total Amount"] - d["Units"]),
        ("Total Amount - Units as Diff3", "Diff3", lambda d: d["Total Amount"] - d["Units"]),
        ("subtract Total Amount from Units as Diff4", "Diff4", lambda d: d["Units"] - d["Total Amount"]),
        ("divide Total Amount by Units as Ratio1", "Ratio1", lambda d: d["Total Amount"] / d["Units"]),
        ("Total Amount / Units as Ratio2", "Ratio2", lambda d: d["Total Amount"] / d["Units"]),
        ("Total Amount divided by Units as Ratio3", "Ratio3", lambda d: d["Total Amount"] / d["Units"]),
        ("Total Amount * 1.1 as WithTax", "WithTax", lambda d: d["Total Amount"] * 1.1),
        ("Units minus 1 as UnitsMinus", "UnitsMinus", lambda d: d["Units"] - 1),
    ]
    for cmd, col, expected in plus_cases:
        s = DataSession(src, output_dir=out, relative_base=ROOT / "examples")
        before = set(s.df.columns)
        r = s.execute(cmd)[0]
        assert col in s.df.columns and col not in before, cmd
        exp = expected(s.df.drop(columns=[col]))
        got = s.df[col]
        assert np.allclose(got.to_numpy(dtype=float), exp.to_numpy(dtype=float), equal_nan=True), cmd

    # automatic name + uniqueness when no 'as <name>' is given
    s = DataSession(src, output_dir=out, relative_base=ROOT / "examples")
    s.execute("multiply Units by 2")
    assert "Units * 2" in s.df.columns
    s.execute("multiply Units by 2")
    assert "Units * 2 (2)" in s.df.columns and np.allclose(s.df["Units * 2"], s.df["Units"] * 2, equal_nan=True)
    assert s.df["Units * 2 (2)"].equals(s.df["Units * 2"])

    # division by zero becomes blank instead of crashing the report
    s = DataSession(src, output_dir=out, relative_base=ROOT / "examples")
    s.execute("Total Amount / 0 as ZeroDiv")
    assert s.df["ZeroDiv"].isna().all()
    s.execute("divide 2 into Units as Half")
    assert np.allclose(s.df["Half"], 2 / s.df["Units"], equal_nan=True)

    # non-numeric columns give a clear error
    s = DataSession(src, output_dir=out, relative_base=ROOT / "examples")
    with pytest.raises(CommandError) as excinfo:
        s.execute("multiply REGION by Units")
    assert "not numeric" in str(excinfo.value).lower()

    # every help / natural order still works (math parser does not steal normal commands)
    s = DataSession(src, output_dir=out, relative_base=ROOT / "examples")
    assert s.execute("sum of Total Amount by REGION")[0].kind == "table"
    assert s.execute("total Total Amount by REGION")[0].kind == "table"
    assert s.execute("average Unit Price (BDT) by Product")[0].kind == "table"

    # the same math works in big-file SQL mode
    csv = tmp_path / "math_big.csv"
    csv.write_text("Units,Price\n2,10\n5,20\n3,7.5\n", encoding="utf-8")
    big_out = tmp_path / "big_math"; big_out.mkdir()
    sb = DataSession(csv, force_big=True, output_dir=big_out, relative_base=tmp_path)
    sb.execute("multiply Units by Price as Total")
    sb.execute("add 100 to Total as Plus100")
    sb.execute("subtract Units from Total as Margin")
    rows = sorted(zip(sb.df["Units"], sb.df["Total"], sb.df["Plus100"], sb.df["Margin"]))
    assert rows == [(2.0, 20.0, 120.0, 18.0), (3.0, 22.5, 122.5, 19.5), (5.0, 100.0, 200.0, 95.0)]


def test_sum_of_all_columns_rows_and_best_seller(tmp_path):
    s = DataSession(SAMPLE_XLSX, output_dir=tmp_path, relative_base=ROOT / "examples")
    num_cols = [c for c in s.df.columns if pd.api.types.is_numeric_dtype(s.df[c]) and not pd.api.types.is_bool_dtype(s.df[c])]
    expected_col_sums = {c: float(s.df[c].sum(skipna=True)) for c in num_cols}
    grand = float(sum(expected_col_sums.values()))

    # every typo / phrasing of "sum of all columns" gives the per-column totals + grand total
    for text in [
        "now do the sum of all colum", "do the sum of all coulm", "sum of all columns",
        "total of each column", "column totals", "sum of all numeric columns", "sum of coulm",
        "what is the sum of all columns?", "sum of every column",
    ]:
        ss = DataSession(SAMPLE_XLSX, output_dir=tmp_path, relative_base=ROOT / "examples")
        r = ss.execute(text)[0]
        assert r.kind == "table" and list(r.df.columns) == ["Column", "Total"], text
        got = dict(zip(r.df["Column"], r.df["Total"]))
        assert set(got) == set(num_cols), text
        for c, v in expected_col_sums.items():
            assert got[c] == pytest.approx(v), (text, c)
        assert f"{grand:,.1f}" in r.message or f"{grand:,.2f}" in r.message

    # "sum of all rows" / "sum of raw" -> one overall grand total number
    for text in ["sum of all rows", "sum of raw", "sum of all raw", "total of everything",
                 "sum of all numbers", "what is the sum of all rows?"]:
        ss = DataSession(SAMPLE_XLSX, output_dir=tmp_path, relative_base=ROOT / "examples")
        r = ss.execute(text)[0]
        assert r.kind == "scalar" and r.title == "Grand Total", text
        assert r.value == pytest.approx(grand), text
        assert "numeric" in r.message.lower()

    # other aggregations across all columns / rows work too
    ss = DataSession(SAMPLE_XLSX, output_dir=tmp_path, relative_base=ROOT / "examples")
    r = ss.execute("average of all columns")[0]
    assert r.kind == "table" and list(r.df.columns) == ["Column", "Average"]
    r = ss.execute("count of all columns")[0]
    assert r.kind == "table" and len(r.df) == len(ss.df.columns)
    r = ss.execute("max of all rows")[0]
    assert r.kind == "scalar" and r.value == pytest.approx(float(ss.df[num_cols].max().max()))
    r = ss.execute("median of all columns")[0]
    assert r.kind == "table"

    # "best seller" style questions: 1-row result with the top group and its total
    expected_top = s.df.groupby("Product")["Total Amount"].sum().idxmax()
    for text in ["sum of best sell", "best seller", "best selling product", "which product sells best",
                 "what is the best selling product?", "total of best seller", "sum of best seller"]:
        ss = DataSession(SAMPLE_XLSX, output_dir=tmp_path, relative_base=ROOT / "examples")
        r = ss.execute(text)[0]
        assert r.kind == "table" and len(r.df) == 1, text
        assert r.df.iloc[0, 0] == expected_top, text
        assert r.df.iloc[0, 1] == pytest.approx(float(s.df.groupby("Product")["Total Amount"].sum().max()))

    # explicit measure wins: best selling product by units
    expected_units_top = s.df.groupby("Product")["Units"].sum().idxmax()
    ss = DataSession(SAMPLE_XLSX, output_dir=tmp_path, relative_base=ROOT / "examples")
    r = ss.execute("best selling product by units")[0]
    assert r.df.iloc[0, 0] == expected_units_top

    # the same ideas work on the single-month benchmark-style CSV
    src = _single_month_export(tmp_path)
    sb = DataSession(src, output_dir=tmp_path, relative_base=tmp_path)
    num_b = [c for c in sb.df.columns if pd.api.types.is_numeric_dtype(sb.df[c])]
    grand_b = float(sb.df[num_b].sum().sum())
    r = sb.execute("sum of all colum")[0]
    assert dict(zip(r.df["Column"], r.df["Total"])) == pytest.approx({c: float(sb.df[c].sum()) for c in num_b})
    r = sb.execute("sum of raw")[0]
    assert r.kind == "scalar" and r.value == pytest.approx(grand_b)
    # best category by the inferred measure (must return exactly one real category)
    r = sb.execute("sum of best sell")[0]
    assert r.kind == "table" and len(r.df) == 1 and r.df.iloc[0, 0] in set(sb.df["algorithm_category"])


def test_sum_all_columns_rows_big_mode_matches_pandas(tmp_path):
    src = tmp_path / "agg_big.csv"
    src.write_text(
        "Product,Region,Units,Amount\n"
        "Widget A,Dhaka,2,100\n"
        "Widget B,Sylhet,5,250\n"
        "Widget A,Sylhet,3,150\n"
        "Gadget C,Dhaka,4,400\n",
        encoding="utf-8",
    )
    big_out = tmp_path / "big_agg"; big_out.mkdir()
    p = DataSession(src, output_dir=tmp_path, relative_base=tmp_path)
    b = DataSession(src, force_big=True, output_dir=big_out, relative_base=tmp_path)
    for cmd in ["sum of all columns", "average of all columns", "max of all columns", "median of all columns"]:
        rp, rb = p.execute(cmd)[0], b.execute(cmd)[0]
        assert rp.kind == rb.kind == "table" and list(rb.df.columns) == list(rp.df.columns)
        assert rb.df["Column"].tolist() == rp.df["Column"].tolist()
        assert np.allclose(rb.df.iloc[:, 1].astype(float), rp.df.iloc[:, 1].astype(float), equal_nan=True), cmd
    for cmd in ["sum of all rows", "sum of raw", "max of all rows", "average of all rows", "median of all rows"]:
        rp, rb = p.execute(cmd)[0], b.execute(cmd)[0]
        assert rp.kind == rb.kind == "scalar", cmd
        assert rb.value == pytest.approx(rp.value), cmd
    rp, rb = p.execute("sum of best sell")[0], b.execute("sum of best sell")[0]
    assert rp.kind == rb.kind == "table" and len(rb.df) == 1
    assert rb.df.iloc[0, 0] == rp.df.iloc[0, 0] == "Gadget C"
    assert rb.df.iloc[0, 1] == pytest.approx(rp.df.iloc[0, 1]) == pytest.approx(400.0)
    for cmd in ["count of all columns", "sum of TOTL amount", "summ of Amount by Region"]:
        rp, rb = p.execute(cmd)[0], b.execute(cmd)[0]
        if rp.kind == "table":
            assert rb.kind == "table" and rb.df.shape == rp.df.shape, cmd
        else:
            assert rb.kind == rp.kind and rb.value == pytest.approx(rp.value), cmd


def test_natural_phrases_greetings_and_chart_requests(tmp_path):
    out = tmp_path

    # greetings / thanks are answered kindly instead of showing a red error
    for text, expect in [("hi", "Hi!"), ("hello!", "Hi!"), ("hey", "Hi!"), ("thanks", "welcome"), ("thank you!", "welcome")]:
        s = DataSession(SAMPLE_XLSX, output_dir=out, relative_base=ROOT / "examples")
        r = s.execute(text)[0]
        assert r.kind == "text" and expect in r.message

    # conversational prefixes are ignored and the real command runs
    s = DataSession(SAMPLE_XLSX, output_dir=out, relative_base=ROOT / "examples")
    assert s.execute("hi how many rows")[0].value == 118
    assert len(s.execute("show me first 5 rows")[0].df) == 5
    assert len(s.execute("please show me the last 3 rows")[0].df) == 3

    # natural chart requests
    for text in [
        "make a chart of total amount by region",
        "make a bar chart of total amount by region",
        "create a line chart of total amount by month",
        "create a pie chart of total amount by region",
        "show me a chart of total amount by region",
        "give me a chart of total amount by region",
        "visualize total amount by month",
        "visualise total amount by month",
        "draw a chart of total amount by region",
    ]:
        s = DataSession(SAMPLE_XLSX, output_dir=out, relative_base=ROOT / "examples")
        r = s.execute(text)[0]
        assert r.kind == "chart" and r.chart is not None, text

    # big-file SQL mode also answers greetings (delegated to the common handler)
    csv = tmp_path / "hello.csv"
    csv.write_text("A,B\n1,2\n", encoding="utf-8")
    big_out = tmp_path / "big_hello"; big_out.mkdir()
    sb = DataSession(csv, force_big=True, output_dir=big_out, relative_base=tmp_path)
    assert sb.execute("hello")[0].kind == "text"
    assert sb.execute("make a chart of total B by A")[0].kind == "chart"


def test_suggestions_always_execute_and_single_month_uses_week(tmp_path):
    src = _single_month_export(tmp_path)
    base = DataSession(src, output_dir=tmp_path, relative_base=tmp_path)
    assert growth_period(base.df) == "week"                 # only one month -> month-over-month is impossible
    cmds = suggestions(base.df)
    assert cmds[0] == "summary" and len(cmds) == 6
    growth = [c for c in cmds if c.startswith("growth ")]
    assert growth and all(c.endswith("by week") for c in growth)
    assert not any(c.startswith("growth ") and c.endswith("by month") for c in cmds)
    for cmd in cmds:
        s = DataSession(src, output_dir=tmp_path, relative_base=tmp_path)
        assert s.execute(cmd)[0] is not None, cmd

    # same guarantee on the demo workbook and on a numeric-free file
    base = _session(tmp_path)
    for cmd in suggestions(base.df):
        s = _session(tmp_path)
        assert s.execute(cmd)[0] is not None, cmd
    text_only = pd.DataFrame({"Region": ["Dhaka", "Sylhet", "Dhaka"], "Note": ["a", "b", "a"]})
    assert suggestions(text_only) == ["summary", "remove duplicates"]


def _make_help_fixture(base: Path) -> None:
    regions = ["Dhaka", "Chattogram"]
    rows = []
    for i in range(12):
        month = (i % 6) + 1
        day = min(5 + (i % 3) * 7, 28)
        rows.append({
            "Order Date": pd.Timestamp(2024, month, day),
            "Delivery Date": pd.Timestamp(2024, month, day) + pd.Timedelta(days=2),
            "Region": regions[i % 2],
            "City": ["Dhaka", "Dhka", "Chattogram", "Chattogrm"][i % 4],
            "Category": ["Electronics", "Grocery"][i % 2],
            "Product ID": ["P1", "P2"][i % 2],
            "Product": ["Widget A", "Widget B"][i % 2],
            "Customer ID": ["C1", "C2", "C3"][i % 3],
            "Customer": ["Alice", "Bob", "Cara"][i % 3],
            "Full Name": ["Alice Khan", "Bob Rahman", "Cara Ali"][i % 3],
            "First": ["Alice", "Bob", "Cara"][i % 3],
            "Last": ["Khan", "Rahman", "Ali"][i % 3],
            "Units": float(2 + i % 5),
            "Unit Price": float(100 + i * 10),
            "Sales": float(5000 + i * 1000),
            "Cost": float(2000 + i * 500),
            "Profit": float(3000 + i * 500),
            "Notes": "n" if i % 4 else None,
            "Payment Status": ["Paid", "Pending"][i % 2],
        })
    with pd.ExcelWriter(base / "help_data.xlsx") as xw:
        pd.DataFrame(rows).to_excel(xw, sheet_name="Sheet1", index=False)
        pd.DataFrame({
            "Customer ID": ["C1", "C2", "C3"],
            "Customer": ["Alice", "Bob", "Cara"],
            "Tier": ["Gold", "Silver", "Gold"],
        }).to_excel(xw, sheet_name="Customers", index=False)
    costs = pd.DataFrame({"Product ID": ["P1", "P2"], "Category": ["Electronics", "Grocery"], "Unit Cost": [60.0, 45.0]})
    costs.to_csv(base / "product_costs.csv", index=False)
    costs.to_excel(base / "product_costs.xlsx", sheet_name="Sheet1", index=False)
    pd.DataFrame({"Product ID": ["P1", "P2"], "Price": [120.0, 80.0]}).to_csv(base / "prices.csv", index=False)


def test_every_help_example_executes_end_to_end(tmp_path):
    """Run literally every example from the help cheat sheet on suitable data (pandas engine)."""
    _make_help_fixture(tmp_path)
    ran = 0
    for _icon, title, items in HELP_SECTIONS:
        for cmd, _desc in items:
            variants = [cmd]
            if "|" in cmd:
                variants = [cmd.replace("0 | median | mean | mode", m) for m in ("0", "median", "mean", "mode")]
            for c in variants:
                s = DataSession(tmp_path / "help_data.xlsx", output_dir=tmp_path, relative_base=tmp_path)
                # the examples are alternatives, so clear columns that another example creates
                if c.startswith('split "Full Name"'):
                    s.execute("drop columns First, Last")
                elif c.startswith("merge First and Last"):
                    s.execute("drop columns Full Name")
                elif c.startswith("add column Profit ="):
                    s.execute("drop columns Profit")
                elif c == "chart it":
                    s.execute("total sales by region")
                try:
                    results = s.execute(c)
                except Exception as exc:  # pragma: no cover - failure message shows the example
                    pytest.fail(f"help example failed ({title}): {c!r} -> {type(exc).__name__}: {exc}")
                assert results, c
                ran += 1
    assert ran >= 60
    assert (tmp_path / "result.xlsx").exists() and (tmp_path / "result.csv").exists()


def test_date_part_filters_match_between_pandas_and_big_mode(tmp_path):
    src = tmp_path / "dates_sales.csv"
    src.write_text(
        "Order Date,Region,Sales\n"
        "2024-01-01,Dhaka,100\n"
        "2024-01-03,Dhaka,200\n"
        "2024-02-05,Sylhet,300\n"
        "2024-03-04,Dhaka,400\n"
        "2024-03-06,Sylhet,50\n"
        "2025-01-06,Dhaka,1000\n",
        encoding="utf-8",
    )
    big_out = tmp_path / "bigout"; big_out.mkdir()
    pd_s = DataSession(src, output_dir=tmp_path, relative_base=tmp_path)
    big_s = DataSession(src, force_big=True, output_dir=big_out, relative_base=tmp_path)
    assert big_s.big is True
    expected = {
        "total sales where region = Dhaka and year = 2024": 700.0,
        "total sales where year = 2025": 1000.0,
        "total sales where month = 2024-03": 450.0,
        "total sales where month of Order Date = 2024-03": 450.0,
        "total sales where Order Date year = 2024": 1050.0,
        "total sales where weekday = Mon": 1800.0,
        "total sales where month name = Jan": 1300.0,
        "total sales where year >= 2025": 1000.0,
        "total sales where region in [Dhaka, Sylhet] and year = 2024": 1050.0,
    }
    for cmd, value in expected.items():
        rp = pd_s.execute(cmd)[0]
        rb = big_s.execute(cmd)[0]
        assert rp.kind == "scalar" and rp.value == pytest.approx(value), cmd
        assert rb.kind == "scalar" and rb.value == pytest.approx(value), cmd
