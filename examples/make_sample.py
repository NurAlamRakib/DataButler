"""Create the messy demo files used in the README and tests.

Run:  python examples/make_sample.py
Outputs (next to this script):
  sample_messy_sales.xlsx   - multi-sheet workbook with lots of real-world mess
  sample_messy_orders.csv   - semicolon CSV with title rows and messy values
"""

from __future__ import annotations

import csv
import random
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
RNG = random.Random(20241228)


def _fmt_date(d: datetime, style: int) -> object:
    """Return a date in one of several real-world formats (day-first convention)."""
    if style == 0:
        return d  # native Excel date
    if style == 1:
        return d.strftime("%d/%m/%Y")
    if style == 2:
        return d.strftime("%Y-%m-%d")
    if style == 3:
        return d.strftime("%d %b %Y")
    return d.strftime("%d.%m.%Y")


def build_sales_rows() -> tuple[list[list[object]], float]:
    customers = [
        ("Rahim Uddin", ["Rahim Uddin", "  Rahim Uddin ", "rahim uddin", "RAHIM UDDIN"]),
        ("Karim Ahmed", ["Karim Ahmed", "Karim  Ahmed", "karim ahmed"]),
        ("Fatima Begum", ["Fatima Begum", "fatima begum"]),
        ("Nusrat Jahan", ["Nusrat Jahan", "Nusrat Jahan ", "NUSRAT JAHAN"]),
        ("Tanvir Hasan", ["Tanvir Hasan", "tanvir hasan"]),
        ("Sadia Islam", ["Sadia Islam", "Sadia Islam "]),
        ("Mehedi Chowdhury", ["Mehedi Chowdhury", "mehedi chowdhury"]),
        ("Ayesha Siddiqua", ["Ayesha Siddiqua", "Ayesha Siddiqua"]),
        ("Jahangir Alam", ["Jahangir Alam", "jahangir alam"]),
        ("Sumaiya Akter", ["Sumaiya Akter", "sumaiya akter"]),
    ]
    regions = {
        "Dhaka": ["Dhaka", "dhaka", "DHAKA", "Dhaka "],
        "Chattogram": ["Chattogram", "chattogram", "Chattogram "],
        "Sylhet": ["Sylhet", "sylhet"],
        "Khulna": ["Khulna", "Khulna "],
        "Rajshahi": ["Rajshahi", "rajshahi"],
    }
    products = {
        "Widget A": ("Widget A", ["Widget A", "widget a", "Widget A "], 450),
        "Gadget B": ("Gadget B", ["Gadget B", "gadget b", "Gadget B "], 1200),
        "Service C": ("Service C", ["Service C", "Service C "], 2500),
        "Premium Plan": ("Premium Plan", ["Premium Plan", "premium plan"], 5000),
        "Basic Plan": ("Basic Plan", ["Basic Plan", "basic plan"], 800),
    }
    payments = {
        "Paid": ["Paid", "paid", "PAID"],
        "Pending": ["Pending", "pending"],
        "Overdue": ["Overdue", "overdue"],
    }
    start = datetime(2024, 1, 1)
    rows: list[list[object]] = []
    total_sum = 0.0
    n_orders = 118
    for i in range(n_orders):
        order_no = 1001 + i
        d = start + timedelta(days=RNG.randint(0, 360), hours=RNG.randint(0, 8))
        d = d.replace(minute=0, second=0, microsecond=0)
        cname, cvariants = RNG.choice(customers)
        region_variants = regions[RNG.choice(list(regions))]
        pname, pvariants, price = products[RNG.choice(list(products))]
        units = RNG.randint(1, 22)
        discount = RNG.choice([0, 0, 0, 0.05, 0.1])
        total = round(units * price * (1 - discount), 2)
        total_sum += total
        date_val = _fmt_date(d, RNG.choice([0, 0, 0, 0, 1, 1, 2, 2, 3, 4]))
        price_val: object = price
        amount_val: object = total
        r = RNG.random()
        if r < 0.35:
            amount_val = f"\u09f3{total:,.2f}"
        elif r < 0.45:
            amount_val = f"{total:,.2f}"
        elif r < 0.50:
            amount_val = f"{total:.0f} BDT"
        if RNG.random() < 0.3:
            price_val = f"{price:,}"
        units_val: object = units
        if RNG.random() < 0.06:
            units_val = "N/A"
        region_val: object = RNG.choice(region_variants)
        pay_val: object = RNG.choice(payments[RNG.choice(list(payments))])
        if RNG.random() < 0.04:
            pay_val = "N/A"
        if RNG.random() < 0.03:
            region_val = None
        if RNG.random() < 0.03:
            amount_val = None
        if RNG.random() < 0.03:
            cname_val: object = "  " + cvariants[0].lower() + " "
        else:
            cname_val = RNG.choice(cvariants)
        rows.append([date_val, cname_val, region_val, RNG.choice(pvariants), units_val, price_val, amount_val, pay_val])
        # a handful of refund-like negative amounts written in accounting style
        if i in {17, 63, 95}:
            rows[-1][6] = f"({abs(total) * 0.25:,.2f})"
            rows[-1][7] = "Refund"

    # a few deliberately blank rows and a repeated header row
    rows.insert(30, [None] * 8)
    rows.insert(61, ["Order Date", "Customer Name", "Region", "Product", "Units", "Unit Price (BDT)", "Total Amount", "Payment Status"])
    rows.insert(62, [None] * 8)
    rows.insert(90, [None] * 8)
    # exact duplicates
    for idx in (5, 5, 22, 47, 47, 88):
        rows.append(list(rows[idx]))
    return rows, total_sum


def build_workbook() -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sales 2024"

    title_font = Font(bold=True, size=16, color="1F3864")
    sub_font = Font(italic=True, size=10, color="595959")
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="2F5597")

    ws.merge_cells("A1:H1")
    ws["A1"] = "BLOSSOM TRADING HOUSE - SALES REPORT 2024"
    ws["A1"].font = title_font
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("A2:H2")
    ws["A2"] = "Prepared by Accounts Team  |  Internal use only"
    ws["A2"].font = sub_font
    ws["A2"].alignment = Alignment(horizontal="center")
    ws.row_dimensions[1].height = 26

    headers = ["  Order  Date ", "Customer Name", "REGION", "Product", "Units", "Unit Price (BDT)", "Total Amount", "Payment Status"]
    for j, h in enumerate(headers, start=1):
        c = ws.cell(row=4, column=j, value=h)
        c.font = head_font
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center")

    rows, total_sum = build_sales_rows()
    date_fmt = "yyyy-mm-dd"
    for i, row in enumerate(rows):
        excel_row = 5 + i
        for j, v in enumerate(row, start=1):
            c = ws.cell(row=excel_row, column=j, value=v)
            if isinstance(v, datetime):
                c.number_format = date_fmt
    last = 5 + len(rows) - 1
    # footer: a grand-total row and a footnote
    ws.cell(row=last + 2, column=6, value="TOTAL")
    ws.cell(row=last + 2, column=7, value=round(total_sum, 2))
    ws.cell(row=last + 3, column=1, value="Source: internal sales system - exported for demo purposes")
    widths = [16, 22, 14, 16, 8, 18, 16, 16]
    for j, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(j)].width = w

    # ---------------- Customers sheet ----------------
    ws2 = wb.create_sheet("Customers")
    cust_headers = ["Customer ID ", "Name", "Email", "Signup Date", "Age", "City", "Phone", "Active?"]
    for j, h in enumerate(cust_headers, start=1):
        c = ws2.cell(row=1, column=j, value=h)
        c.font = head_font
        c.fill = head_fill
    people = [
        ("Rahim Uddin", "rahim.uddin@example.com", "Dhaka", "01712345678"),
        ("Karim Ahmed", "karim.ahmed@example.com", "Chattogram", "+8801812345678"),
        ("Fatima Begum", "fatima.begum@example.com", "Sylhet", "01722334455"),
        ("Nusrat Jahan", "nusrat.jahan@example.com", "Dhaka", "01833445566"),
        ("Tanvir Hasan", "tanvir.hasan@example.com", "Khulna", "+8801912345678"),
        ("Sadia Islam", "sadia.islam@example.com", "Rajshahi", "01744556677"),
        ("Mehedi Chowdhury", "mehedi.chowdhury@example.com", "Chattogram", "01855667788"),
        ("Ayesha Siddiqua", "ayesha.siddiqua@example.com", "Dhaka", "01966778899"),
        ("Jahangir Alam", "jahangir.alam@example.com", "Sylhet", "01777889900"),
        ("Sumaiya Akter", "sumaiya.akter@example.com", "Khulna", "01888990011"),
    ]
    cust_rows: list[list[object]] = []
    for k, (name, email, city, phone) in enumerate(people):
        for rep in range(3):
            idx = k * 3 + rep + 100
            signup = _fmt_date(datetime(2023, 1, 10) + timedelta(days=RNG.randint(0, 500)), RNG.choice([0, 1, 2, 3]))
            age: object = RNG.randint(21, 58)
            if RNG.random() < 0.1:
                age = "N/A"
            active: object = RNG.choice(["Yes", "yes", "No", "TRUE", "FALSE", "Yes", "No"])
            if k == 4 and rep == 1:
                active = "n/a"
            em = email.upper() if rep == 2 else email
            nm = ("  " + name.lower() + " ") if rep == 1 else name
            ph = phone
            cust_rows.append([f"C-{idx}", nm, em, signup, age, city, ph, active])
    cust_rows.insert(13, [None] * 8)
    cust_rows.append(list(cust_rows[2]))
    cust_rows.append(list(cust_rows[19]))
    for i, row in enumerate(cust_rows):
        for j, v in enumerate(row, start=1):
            c = ws2.cell(row=2 + i, column=j, value=v)
            if isinstance(v, datetime):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([12, 22, 30, 14, 8, 14, 16, 10], start=1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    # ---------------- Targets sheet (small and almost clean) ----------------
    ws3 = wb.create_sheet("Targets")
    ws3.append(["Region", "Target 2025 (BDT)", "Owner"])
    for region, target, owner in [
        ("Dhaka", 2500000, "R. Uddin"),
        ("Chattogram", 1800000, "K. Ahmed"),
        ("Sylhet", 900000, "F. Begum"),
        ("Khulna", 750000, "T. Hasan"),
        ("Rajshahi", 700000, "S. Islam"),
    ]:
        ws3.append([region, target, owner])
    for j, w in enumerate([14, 20, 14], start=1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    out = HERE / "sample_messy_sales.xlsx"
    wb.save(out)
    return out


def build_csv() -> Path:
    out = HERE / "sample_messy_orders.csv"
    rows = []
    cities = {"Dhaka": ["Dhaka", "dhaka", " DHAKA "], "Sylhet": ["Sylhet", "sylhet"], "Khulna": ["Khulna", "Khulna "]}
    statuses = ["Delivered", "delivered", "Cancelled", "Pending", "pending"]
    start = datetime(2025, 1, 2)
    for i in range(60):
        d = (start + timedelta(days=RNG.randint(0, 120))).strftime(RNG.choice(["%d/%m/%Y", "%Y-%m-%d", "%d %b %Y"]))
        city = RNG.choice(cities[RNG.choice(list(cities))])
        amount: object = RNG.randint(500, 25000)
        if RNG.random() < 0.35:
            amount = f"{amount:,}.00"
        if RNG.random() < 0.06:
            amount = "N/A"
        status = RNG.choice(statuses)
        rows.append([f"ORD-{5000 + i}", d, city, amount, status])
    rows.insert(20, ["ORD-5000", "02/01/2025", "Dhaka", "1,500.00", "Delivered"])  # duplicate of first row
    with open(out, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh, delimiter=";")
        w.writerow(["ACME ONLINE ORDERS EXPORT"])
        w.writerow(["Generated: 12/03/2025 by order system"])
        w.writerow([])
        w.writerow(["order id", "order_date", "city", "amount", "status"])
        w.writerows(rows)
        w.writerow([])
        w.writerow(["NOTE: amounts are in BDT and include VAT where applicable"])
    return out


def build_lookup_csv() -> Path:
    """A small second table used by the join / lookup demo command."""
    out = HERE / "sample_product_costs.csv"
    with open(out, "w", encoding="utf-8", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["Product", "Category", "Unit Cost (BDT)", "Supplier"])
        w.writerow(["Widget A", "Hardware", 280, "GlobalTech Ltd"])
        w.writerow(["Gadget B", "Hardware", 760, "GlobalTech Ltd"])
        w.writerow(["Service C", "Services", 1600, "FieldPro BD"])
        w.writerow(["Premium Plan", "Subscription", 3000, "CloudSuite"])
        w.writerow(["Basic Plan", "Subscription", 450, "CloudSuite"])
    return out


if __name__ == "__main__":
    xlsx = build_workbook()
    csv_path = build_csv()
    lookup_path = build_lookup_csv()
    print("Wrote", xlsx)
    print("Wrote", csv_path)
    print("Wrote", lookup_path)
