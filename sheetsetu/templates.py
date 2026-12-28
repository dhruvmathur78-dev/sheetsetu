"""Built-in sample data and ready templates (Sales / Attendance / Inventory).

The sample sales data is deliberately dirty — duplicate rows, missing
values, numbers and dates stored as text, extra spaces, casing variants
and a blank column — so the one-click Auto-Clean demo shows real work
with no file needed. It is sample data and is labelled as such in the UI.
"""
from __future__ import annotations

import io
import random

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

HEADER_FILL = PatternFill("solid", fgColor="0F766E")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF")


def sample_dirty_sales() -> pd.DataFrame:
    rng = random.Random(42)
    cities = ["Jaipur", "Delhi", "Mumbai", "Pune", "Surat"]
    catalogue = {
        "Electronics": [("Wireless Mouse", 899), ("USB Cable", 299), ("Bluetooth Speaker", 2499)],
        "Clothing": [("Cotton T-Shirt", 599), ("Denim Jeans", 1499), ("Kurta", 999)],
        "Grocery": [("Atta 10kg", 450), ("Basmati Rice 5kg", 650), ("Masala Box", 350)],
    }
    rows = []
    for i in range(1, 49):
        city = cities[i % len(cities)]
        category = list(catalogue)[i % 3]
        product, price = catalogue[category][(i // 3) % 3]
        qty = rng.randint(1, 5)
        sales = qty * price
        profit = round(sales * rng.uniform(0.08, 0.25))
        day = rng.randint(1, 28)
        month = rng.randint(1, 6)
        # Mixed date formats, all as text — classic raw-data problem.
        date_text = [
            f"2026-{month:02d}-{day:02d}",
            f"{day:02d}/{month:02d}/2026",
            f"{day:02d}-{month:02d}-2026",
        ][i % 3]
        rows.append(
            {
                "Order_ID": f"ORD-{1000 + i}",
                "Date": date_text,
                "City": city,
                "Category": category,
                "Product": product,
                "Quantity": qty,
                "Price": price,
                "Sales": sales,
                "Profit": profit,
                "": None,
            }
        )
    df = pd.DataFrame(rows).astype(object)
    # --- Introduce realistic dirt -------------------------------------
    df.loc[4, "City"] = " jaipur "          # spaces + lowercase
    df.loc[9, "City"] = "JAIPUR"            # casing variant
    df.loc[15, "City"] = "delhi"
    df.loc[6, "City"] = " Mumbai"
    df.loc[4, "Sales"] = f"₹{int(df.loc[4, 'Sales']):,}"  # number as text with symbol
    df.loc[9, "Sales"] = f"{int(df.loc[9, 'Sales']):,}"  # number as text with comma
    df.loc[14, "Price"] = f"₹{int(df.loc[14, 'Price']):,}"
    df.loc[6, "Quantity"] = str(df.loc[6, "Quantity"])  # quantity as text
    df.loc[3, "Profit"] = None              # missing values
    df.loc[11, "Profit"] = None
    df.loc[20, "Category"] = None
    df.loc[25, "City"] = None
    # Exact duplicate rows + one fully blank row.
    duplicates = df.iloc[[0, 1, 2]].copy()
    blank = pd.DataFrame([{c: None for c in df.columns}])
    df = pd.concat([df.iloc[:10], blank, df.iloc[10:], duplicates], ignore_index=True)
    return df


def sample_city_info() -> pd.DataFrame:
    """Second sheet for the lookup demo. Surat is intentionally missing
    so unmatched rows are visible; Indore has no orders."""
    return pd.DataFrame(
        {
            "City": ["Jaipur", "Delhi", "Mumbai", "Pune", "Indore"],
            "Region": ["Rajasthan", "North", "West", "West", "Central"],
            "Manager": ["Asha Verma", "Rohit Singh", "Sneha Patil", "Karan Mehta", "Neha Jain"],
        }
    )


def sample_workbook_bytes() -> bytes:
    wb = Workbook()
    sales = sample_dirty_sales()
    ws = wb.active
    ws.title = "Sales_Raw"
    ws.append([str(c) for c in sales.columns])
    for row in sales.itertuples(index=False):
        ws.append([None if pd.isna(v) else v for v in row])
    info = sample_city_info()
    ws2 = wb.create_sheet("City_Info")
    ws2.append(list(info.columns))
    for row in info.itertuples(index=False):
        ws2.append(list(row))
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


TEMPLATES: dict[str, dict] = {
    "Sales": {
        "description": "Roz ki sales entry ke liye — date, customer, city, product, quantity, price, sales, profit.",
        "columns": ["Date", "Order_ID", "Customer", "City", "Category",
                    "Product", "Quantity", "Price", "Sales", "Profit"],
        "rows": [
            ["2026-01-05", "ORD-2001", "Ramesh Gupta", "Jaipur", "Electronics", "Wireless Mouse", 2, 899, 1798, 320],
            ["2026-01-06", "ORD-2002", "Priya Sharma", "Delhi", "Clothing", "Cotton T-Shirt", 3, 599, 1797, 410],
            ["2026-01-07", "ORD-2003", "Amit Patel", "Mumbai", "Grocery", "Atta 10kg", 4, 450, 1800, 210],
            ["2026-01-08", "ORD-2004", "Sana Khan", "Jaipur", "Electronics", "Bluetooth Speaker", 1, 2499, 2499, 560],
            ["2026-01-09", "ORD-2005", "Vikram Yadav", "Pune", "Clothing", "Denim Jeans", 2, 1499, 2998, 720],
            ["2026-01-10", "ORD-2006", "Meera Joshi", "Delhi", "Grocery", "Basmati Rice 5kg", 5, 650, 3250, 390],
            ["2026-01-11", "ORD-2007", "Arjun Nair", "Mumbai", "Electronics", "USB Cable", 10, 299, 2990, 640],
            ["2026-01-12", "ORD-2008", "Kavita Singh", "Jaipur", "Clothing", "Kurta", 2, 999, 1998, 450],
        ],
    },
    "Attendance": {
        "description": "Team ki haziri ke liye — date, employee, department, status, check-in/out, hours.",
        "columns": ["Date", "Employee_ID", "Employee_Name", "Department",
                    "Status", "Check_In", "Check_Out", "Hours"],
        "rows": [
            ["2026-01-05", "EMP-01", "Rahul Verma", "Sales", "Present", "09:05", "18:10", 9.1],
            ["2026-01-05", "EMP-02", "Anita Desai", "Accounts", "Present", "09:15", "18:00", 8.8],
            ["2026-01-05", "EMP-03", "Mohit Kumar", "Sales", "Absent", None, None, 0],
            ["2026-01-05", "EMP-04", "Farah Sheikh", "Support", "Present", "09:00", "17:45", 8.8],
            ["2026-01-06", "EMP-01", "Rahul Verma", "Sales", "Present", "09:02", "18:05", 9.0],
            ["2026-01-06", "EMP-02", "Anita Desai", "Accounts", "Leave", None, None, 0],
            ["2026-01-06", "EMP-03", "Mohit Kumar", "Sales", "Present", "09:20", "18:15", 8.9],
            ["2026-01-06", "EMP-04", "Farah Sheikh", "Support", "Present", "09:10", "18:00", 8.8],
        ],
    },
    "Inventory": {
        "description": "Godam/stock ke liye — SKU, product, warehouse, stock, reorder level, price, supplier.",
        "columns": ["SKU", "Product", "Category", "Warehouse",
                    "Stock_Qty", "Reorder_Level", "Unit_Price", "Supplier"],
        "rows": [
            ["SKU-101", "Wireless Mouse", "Electronics", "Jaipur Godam", 120, 30, 899, "TechSupply Co"],
            ["SKU-102", "USB Cable", "Electronics", "Jaipur Godam", 450, 100, 299, "TechSupply Co"],
            ["SKU-201", "Cotton T-Shirt", "Clothing", "Delhi Godam", 80, 40, 599, "GarmentHub"],
            ["SKU-202", "Denim Jeans", "Clothing", "Delhi Godam", 25, 30, 1499, "GarmentHub"],
            ["SKU-301", "Atta 10kg", "Grocery", "Jaipur Godam", 200, 50, 450, "FreshMart Wholesale"],
            ["SKU-302", "Basmati Rice 5kg", "Grocery", "Mumbai Godam", 60, 40, 650, "FreshMart Wholesale"],
            ["SKU-103", "Bluetooth Speaker", "Electronics", "Mumbai Godam", 18, 20, 2499, "TechSupply Co"],
            ["SKU-203", "Kurta", "Clothing", "Jaipur Godam", 95, 25, 999, "GarmentHub"],
        ],
    },
}


def template_frame(name: str) -> pd.DataFrame:
    if name not in TEMPLATES:
        raise ValueError(f"Template '{name}' nahi hai. Options: {', '.join(TEMPLATES)}")
    spec = TEMPLATES[name]
    return pd.DataFrame(spec["rows"], columns=spec["columns"])


def _style_header(ws, n_cols: int) -> None:
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def template_workbook_bytes(name: str) -> bytes:
    frame = template_frame(name)
    spec = TEMPLATES[name]
    wb = Workbook()
    info = wb.active
    info.title = "Instructions"
    info["A1"] = f"SheetSetu — {name} Template"
    info["A1"].font = Font(name="Calibri", size=16, bold=True, color="0F766E")
    info["A3"] = spec["description"]
    info["A4"] = "Sample rows sirf example hain — apna data inke neeche ya inhe badal kar bharo."
    info["A5"] = "Phir file ko SheetSetu me upload karo: auto-clean, formula, lookup, charts sab ek click me."
    info.column_dimensions["A"].width = 110

    ws = wb.create_sheet(name)
    ws.append(list(frame.columns))
    for row in frame.itertuples(index=False):
        ws.append([None if pd.isna(v) else v for v in row])
    _style_header(ws, len(frame.columns))
    for i, col in enumerate(frame.columns, start=1):
        width = max(14, min(28, int(frame[col].astype(str).str.len().max() or 10) + 4))
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = width
    if name == "Attendance":
        status_col = list(frame.columns).index("Status") + 1
        letter = ws.cell(row=1, column=status_col).column_letter
        validation = DataValidation(
            type="list", formula1='"Present,Absent,Leave,Half Day"', allow_blank=True
        )
        ws.add_data_validation(validation)
        validation.add(f"{letter}2:{letter}500")
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()
