"""Read all the monthly Excel files, clean them and create one report.

Put the files in data/raw and run:  python python/02_build_report.py
"""

import re
import sys
from collections import Counter
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

from report_excel import write_report

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
NAMES = ROOT / "config" / "names.xlsx"
REPORT = ROOT / "output" / "sales_report.xlsx"

FIELDS = ["Sale ID", "Date", "Store", "Product", "Quantity", "Unit price", "Total"]
MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"]
DATE_FORMATS = ["%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d.%m.%Y", "%d-%m-%Y", "%B %d, %Y", "%b %d, %Y"]


# ---------- Small cleaning functions ----------

def simplify(text):
    """'Down town ' and 'DOWNTOWN' both become 'downtown'."""
    return "".join(c for c in str(text).lower() if c.isalnum())


def is_empty(value):
    return value is None or str(value).strip() == ""


def show(value):
    """Write an original value as text for the review list."""
    if is_empty(value):
        return "(empty)"
    return str(value.date()) if isinstance(value, datetime) else str(value).strip()


def month_of_file(name):
    """Find the year and month in a file name, for example 'Feb 2026 sales.xlsx'."""
    text = Path(name).stem.lower()
    word = re.search(r"(?<![a-z])(" + "|".join(MONTHS) + r")[a-z]*[^a-z0-9]*(20\d\d|\d\d)(?!\d)", text)
    if word:
        return int(word[2]) % 100 + 2000, MONTHS.index(word[1]) + 1
    number = re.search(r"(?<!\d)(20\d\d)[-_. ]?(0[1-9]|1[0-2])(?!\d)", text)
    if number:
        return int(number[1]), int(number[2])
    number = re.search(r"(?<!\d)(0?[1-9]|1[0-2])[-_. ](20\d\d)(?!\d)", text)
    if number:
        return int(number[2]), int(number[1])
    return None


def clean_date(value, year, month):
    """Return a date. If 03/04 has two meanings, use the one in the month of the file."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    options = set()
    for date_format in DATE_FORMATS:
        try:
            options.add(datetime.strptime(str(value).strip(), date_format).date())
        except ValueError:
            pass
    in_month = [d for d in options if (d.year, d.month) == (year, month)]
    if in_month:
        return in_month[0]
    return options.pop() if len(options) == 1 else None


def clean_number(value):
    """Turn '$1,234.50', '1.234,50' or '(20.00)' into a number."""
    if is_empty(value):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    negative = "-" in text or text.startswith("(")
    text = re.sub(r"[^\d.,]", "", text)
    comma, point = text.rfind(","), text.rfind(".")
    if comma >= 0 and point >= 0:  # the last symbol is the decimal one
        thousands = "," if point > comma else "."
        text = text.replace(thousands, "").replace(",", ".")
    elif re.fullmatch(r"\d{1,3}([.,]\d{3})+", text):  # 1,234 is one thousand
        text = re.sub(r"[.,]", "", text)
    else:
        text = text.replace(",", ".")
    try:
        return -float(text) if negative else float(text)
    except ValueError:
        return None


def clean_id(value):
    """Turn 10001, 's-10001' or 'S10001' into 'S-10001'."""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    match = re.fullmatch(r"s?(\d+)", simplify(value))
    return f"S-{match[1]}" if match else None


# ---------- Read the files ----------

def read_names():
    """Read the lists of names that the user can edit."""
    names = {}
    for sheet in ["Columns", "Stores", "Products"]:
        table = pd.read_excel(NAMES, sheet_name=sheet, dtype=str).dropna(subset=["Name in the files"])
        names[sheet] = dict(zip(table["Name in the files"].map(simplify), table["Standard name"].str.strip()))
        if sheet == "Products":
            names["Categories"] = dict(zip(table["Standard name"].str.strip(), table["Category"]))
    return names


def find_header(cells, columns):
    """Return {position: field} if this row has the column names."""
    found = {}
    for position, value in enumerate(cells):
        field = columns.get(simplify(value)) if isinstance(value, str) else None
        if field and field not in found.values():
            found[position] = field
    return found if len(found) >= 5 else None


def read_sheet(sheet, columns, log):
    """Return the sale rows of one sheet as dictionaries."""
    grid = [list(row) for row in sheet.iter_rows(values_only=True)]
    for area in sheet.merged_cells.ranges:  # copy a merged store name to all its rows
        if area.min_col == area.max_col:
            for r in range(area.min_row, area.max_row):
                grid[r][area.min_col - 1] = grid[area.min_row - 1][area.min_col - 1]

    header, rows = None, []
    for number, cells in enumerate(grid, 1):
        if all(is_empty(c) for c in cells):
            continue
        new_header = find_header(cells, columns)
        if new_header:
            log["Titles and headers"] += 1
            header = new_header
            continue
        if header is None:
            log["Titles and headers"] += 1
            continue
        row = {field: cells[position] for position, field in header.items()}
        is_total = any(isinstance(c, str) and re.match(r"\s*(sub|grand )?-?total\b", c.lower()) for c in cells)
        if is_total and clean_id(row.get("Sale ID")) is None:
            log["Total rows"] += 1
            continue
        if all(is_empty(v) for v in row.values()):
            log["Titles and headers"] += 1
            continue
        if "Store" not in header.values():
            row["Store"] = sheet.title  # one sheet per store
        row["Sheet"], row["Row"] = sheet.title, number
        rows.append(row)
    if header is None:
        print(f"  Note: sheet '{sheet.title}' has no sales table, so it was skipped.")
    return rows


def clean_row(row, year, month, names, fixes):
    """Clean one sale. 'Problem' explains why a person must review it."""
    problems = []
    original = {field: row.get(field) for field in FIELDS}

    sale_id = None if is_empty(original["Sale ID"]) else clean_id(original["Sale ID"])
    if sale_id is None:
        problems.append("Sale ID is missing or not valid")
    elif str(original["Sale ID"]) != sale_id:
        fixes["Sale IDs written in one format"] += 1

    day = None if is_empty(original["Date"]) else clean_date(original["Date"], year, month)
    if day is None:
        problems.append("Date is missing or not clear")
    elif isinstance(original["Date"], str):
        fixes["Dates changed from text to real dates"] += 1

    clean_names = {}
    for field, sheet in [("Store", "Stores"), ("Product", "Products")]:
        value = original[field]
        clean_names[field] = None if is_empty(value) else names[sheet].get(simplify(value))
        if is_empty(value):
            problems.append(f"{field} is missing")
        elif clean_names[field] is None:
            problems.append(f"{field} is not in config/names.xlsx")
        elif value != clean_names[field]:
            fixes[f"{field} names corrected"] += 1

    numbers = [clean_number(original[f]) for f in ["Quantity", "Unit price", "Total"]]
    for field, number in zip(["Quantity", "Unit price", "Total"], numbers):
        if number is not None and isinstance(original[field], str):
            fixes["Numbers changed from text to real numbers"] += 1
    quantity, price, total = numbers
    missing = numbers.count(None)
    if missing == 1:  # two values are enough to calculate the third one
        if total is None:
            total = round(quantity * price, 2)
        elif price is None and quantity:
            price = round(total / quantity, 2)
        elif quantity is None and price:
            quantity = round(total / price, 4)
    if None in (quantity, price, total):
        problems.append("Quantity, unit price or total is missing")
    elif quantity != int(quantity):
        problems.append("Quantity is not a whole number")
    elif abs(quantity * price - total) > 0.01:
        problems.append("Total is not quantity x unit price")
    elif missing:
        fixes["Missing values calculated"] += 1

    return {
        "Sale ID": sale_id, "Date": day, **clean_names,
        "Category": names["Categories"].get(clean_names["Product"]),
        "Quantity": quantity, "Unit price": price, "Total": total,
        "Sheet": row["Sheet"], "Row": row["Row"], "Problem": "; ".join(problems),
        "Original": " | ".join(show(v) for v in original.values()),
    }


# ---------- Put everything together ----------

def read_all_files(names):
    files = [f for f in RAW.glob("*.xlsx") if not f.name.startswith("~$")]
    if not files:
        sys.exit(f"There are no .xlsx files in {RAW}")
    unknown = [f.name for f in files if month_of_file(f.name) is None]
    if unknown:
        sys.exit(f"Add the month and year to these file names: {', '.join(unknown)}")

    sales, logs, fixes = [], [], Counter()
    for file in sorted(files, key=lambda f: (month_of_file(f.name), f.name)):
        print(f"Reading {file.name}")
        year, month = month_of_file(file.name)
        log = {"File": file.name, "Titles and headers": 0, "Total rows": 0}
        rows = []
        for sheet in load_workbook(file, data_only=True).worksheets:
            rows += read_sheet(sheet, names["Columns"], log)
        if not rows:
            sys.exit(f"No sales found in {file.name}. Check the column names in config/names.xlsx")
        for row in rows:
            clean = clean_row(row, year, month, names, fixes)
            sales.append({**clean, "File": file.name, "File month": (year, month)})
        log["Sales rows"] = len(rows)
        logs.append(log)
    return pd.DataFrame(sales), pd.DataFrame(logs), fixes


def separate(sales):
    """Split the rows in three groups: clean, repeated and to review."""
    sale_fields = ["Sale ID", "Date", "Store", "Product", "Quantity", "Unit price", "Total"]
    good = sales["Problem"] == ""
    repeated = good & sales[good].duplicated(sale_fields).reindex(sales.index, fill_value=False)
    left = good & ~repeated

    in_month = [d is not None and (d.year, d.month) == m for d, m in zip(sales["Date"], sales["File month"])]
    sales.loc[left & ~pd.Series(in_month, index=sales.index), "Problem"] = "Date is outside the month of the file"
    conflict = left & sales[left].duplicated("Sale ID", keep=False).reindex(sales.index, fill_value=False)
    sales.loc[conflict, "Problem"] = "Same sale ID with different data"

    review = sales["Problem"] != ""
    return sales[~review & ~repeated], sales[repeated], sales[review]


def main():
    names = read_names()
    sales, log, fixes = read_all_files(names)
    clean, repeated, review = separate(sales)
    if clean.empty:
        sys.exit("No clean rows to report. Check config/names.xlsx")

    for title, group in [("Repeated rows", repeated), ("Rows to review", review), ("Clean rows", clean)]:
        log[title] = log["File"].map(group["File"].value_counts()).fillna(0).astype(int)

    REPORT.parent.mkdir(exist_ok=True)
    try:
        write_report(REPORT, clean, review, log, fixes)
    except PermissionError:
        sys.exit("Close sales_report.xlsx in Excel and run the script again.")

    print(f"\n{len(sales):,} sales rows read from {len(log)} files")
    print(f"  {len(repeated):,} repeated rows removed")
    print(f"  {len(review):,} rows to review")
    print(f"  {len(clean):,} clean rows, total sales ${clean['Total'].sum():,.2f}")
    print(f"Report saved in {REPORT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
