"""Create six messy monthly Excel files with fictional sales data.

You only need this script to rebuild the sample files. The report does not use it.
It also saves the correct answer in data/expected, so 03_check_result.py can
compare the report with it.
"""

import csv
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
EXPECTED = ROOT / "data" / "expected"
YEAR = 2026

STORES = {"Downtown": 38, "Riverside": 27, "Lakeside": 21, "Airport": 14}
PRODUCTS = {  # product: (category, price, how often it is sold)
    "Oak Dining Table": ("Furniture", 489.00, 4),
    "Lounge Chair": ("Furniture", 259.00, 7),
    "Bookshelf": ("Furniture", 179.50, 8),
    "Table Lamp": ("Decor", 45.90, 16),
    "Wall Mirror": ("Decor", 89.00, 9),
    "Wool Rug": ("Decor", 149.00, 8),
    "Cookware Set": ("Kitchen", 129.90, 13),
    "Coffee Maker": ("Kitchen", 74.50, 15),
    "Cotton Sheets": ("Bedding", 59.90, 18),
    "Down Pillow": ("Bedding", 34.90, 20),
}
SALES_PER_MONTH = {1: 188, 2: 176, 3: 214, 4: 225, 5: 262, 6: 241}

# Different ways to write the same name
STORE_VARIANTS = {
    "Downtown": ["Downtown", "DOWNTOWN", "downtown ", "Down town", "Downtown Store"],
    "Riverside": ["Riverside", "RIVERSIDE", " riverside", "River side", "Riverside Store"],
    "Lakeside": ["Lakeside", "LAKESIDE", "lakeside ", "Lake side"],
    "Airport": ["Airport", "AIRPORT", "airport", "Air port"],
}
PRODUCT_VARIANTS = {
    "Oak Dining Table": ["Oak Dining Table", "OAK DINING TABLE", "Dining Table Oak", "oak dining  table"],
    "Lounge Chair": ["Lounge Chair", "lounge chair", "Chair, Lounge"],
    "Bookshelf": ["Bookshelf", "Book shelf", "BOOKSHELF"],
    "Table Lamp": ["Table Lamp", "table lamp", "Lamp - Table"],
    "Wall Mirror": ["Wall Mirror", "WALL MIRROR", "wall mirror "],
    "Wool Rug": ["Wool Rug", "wool rug", "Rug Wool"],
    "Cookware Set": ["Cookware Set", "Cook ware set", "COOKWARE SET"],
    "Coffee Maker": ["Coffee Maker", "coffee maker", "Coffeemaker"],
    "Cotton Sheets": ["Cotton Sheets", "cotton sheets", "Sheets Cotton"],
    "Down Pillow": ["Down Pillow", "DOWN PILLOW", "Pillow Down"],
}

rng = random.Random(2026)


def create_sales():
    """Create the correct data, before adding any errors."""
    sales, number = {}, 10001
    for month, count in SALES_PER_MONTH.items():
        first = date(YEAR, month, 1)
        days = (date(YEAR, month + 1, 1) - first).days
        dates = sorted(first + timedelta(rng.randrange(days)) for _ in range(count))
        sales[month] = []
        for day in dates:
            product = rng.choices(list(PRODUCTS), [p[2] for p in PRODUCTS.values()])[0]
            category, price, _ = PRODUCTS[product]
            quantity = 1 if price > 200 else rng.choices([1, 2, 3, 4, 6], [45, 30, 12, 9, 4])[0]
            if rng.random() < 0.012:
                quantity = -1  # a return
            sales[month].append({
                "id": f"S-{number}", "date": day,
                "store": rng.choices(list(STORES), list(STORES.values()))[0],
                "product": product, "category": category,
                "quantity": quantity, "price": price, "total": round(quantity * price, 2),
            })
            number += 1
    return sales


def messy(rows, variants=True):
    """Copy the rows so we can break them. Optionally change how names are written."""
    rows = [dict(row) for row in rows]
    if variants:
        for row in rows:
            row["store"] = rng.choice(STORE_VARIANTS[row["store"]])
            row["product"] = rng.choice(PRODUCT_VARIANTS[row["product"]])
    return rows


def pick(rows, count, used):
    """Choose rows that have no other error yet."""
    chosen = rng.sample([r for r in rows if r["id"] not in used and r["quantity"] > 0], count)
    used.update(r["id"] for r in chosen)
    return chosen


def insert_copies(rows, count, used):
    """Repeat some rows a few lines below the original."""
    for row in pick(rows, count, used):
        rows.insert(min(rows.index(row) + rng.randint(1, 12), len(rows)), dict(row))


def money_us(value):
    return f"${value:,.2f}" if value >= 0 else f"-${-value:,.2f}"


def money_eu(value):
    return f"{value:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")


def write_header(sheet, row, names, color=None):
    for column, name in enumerate(names, 1):
        cell = sheet.cell(row, column, name)
        cell.font = Font(bold=True)
        if color:
            cell.fill = PatternFill("solid", fgColor=color)


def set_widths(sheet, widths):
    for letter, width in zip("ABCDEFGHIJ", widths):
        sheet.column_dimensions[letter].width = width


def january(rows, review):
    """Title rows on top, a total at the end, some empty cells."""
    used, rows = set(), messy(rows, variants=False)
    for row in pick(rows, 4, used):
        row["total"] = None
    for row in pick(rows, 3, used):
        row["price"] = None
    for row in pick(rows, 2, used):
        row["store"] = None
        review[row["id"]] = "Store is missing"
    book = Workbook()
    sheet = book.active
    sheet.title = "January"
    sheet["A1"] = "Brightleaf Home - Monthly sales"
    sheet["A1"].font = Font(bold=True, size=14)
    sheet["A2"] = "January 2026"
    write_header(sheet, 4, ["Sale ID", "Date", "Store", "Product", "Quantity", "Unit price", "Total"], "D9E1F2")
    for r, row in enumerate(rows, 5):
        for c, key in enumerate(["id", "date", "store", "product", "quantity", "price", "total"], 1):
            sheet.cell(r, c, row[key])
        sheet.cell(r, 2).number_format = "yyyy-mm-dd"
    sheet.cell(sheet.max_row + 2, 1, "TOTAL").font = Font(bold=True)
    sheet.cell(sheet.max_row, 7, round(sum(r["total"] or 0 for r in rows), 2))
    set_widths(sheet, [11, 12, 14, 20, 10, 11, 11])
    book.save(RAW / "sales_january_2026.xlsx")


def february(rows, previous, review):
    """One sheet per store, dates as text (day/month/year), late January sales repeated."""
    used, rows = set(), messy(rows)
    stores = {i: s for s, options in STORE_VARIANTS.items() for i in options}
    rows = [dict(r) for r in previous[-6:] if r["id"] not in review] + rows
    for row in pick(rows[6:], 3, used):
        row["quantity"] = None
    book = Workbook()
    book.remove(book.active)
    for store in STORES:
        sheet = book.create_sheet(store)
        write_header(sheet, 1, ["Order No", "Sale Date", "Item", "Qty", "Price", "Amount"])
        for r, row in enumerate([x for x in rows if stores[x["store"]] == store], 2):
            values = [row["id"], row["date"].strftime("%d/%m/%Y"), row["product"],
                      row["quantity"], row["price"], row["total"]]
            for c, value in enumerate(values, 1):
                sheet.cell(r, c, value)
        set_widths(sheet, [10, 12, 20, 6, 9, 10])
    book.save(RAW / "Feb 2026 sales.xlsx")


def march(rows, review):
    """Amounts and dates as text, empty rows, mixed names, repeated rows."""
    used, rows = set(), messy(rows)
    for row in pick(rows, 2, used):
        row["total"] = round(row["total"] + rng.choice([10, 100]), 2)
        review[row["id"]] = "Total is not quantity x unit price"
    insert_copies(rows, 9, used)
    book = Workbook()
    sheet = book.active
    sheet.title = "Sheet1"
    write_header(sheet, 1, ["SALE ID", "DATE", "STORE", "PRODUCT", "QTY", "UNIT PRICE", "TOTAL SALE"], "FFFF00")
    r = 2
    for row in rows:
        if rng.random() < 0.06:
            r += 1  # leave an empty row
        values = [row["id"], row["date"].strftime("%m/%d/%Y"), row["store"], row["product"],
                  str(row["quantity"]), money_us(row["price"]), money_us(row["total"])]
        for c, value in enumerate(values, 1):
            sheet.cell(r, c, value)
        r += 1
    set_widths(sheet, [10, 12, 16, 20, 6, 11, 12])
    book.save(RAW / "03-2026 SALES final.xlsx")


def april(rows, review):
    """Other column order, extra column, subtotals by store, three date formats."""
    used, rows = set(), messy(rows)
    for row in pick(rows, 1, used):
        row["product"] = "Garden Bench"
        review[row["id"]] = "Product is not in config/names.xlsx"
    for row in pick(rows, 1, used):
        row["date"] = row["date"].replace(year=2025)
        review[row["id"]] = "Date is outside the month of the file"
    names = {i: s for s, options in STORE_VARIANTS.items() for i in options}
    book = Workbook()
    sheet = book.active
    sheet.title = "Data"
    write_header(sheet, 2, ["Branch", "Product name", "Date of sale", "Units", "Price (USD)",
                            "Total (USD)", "Notes", "ID"], "C6E0B4")
    r = 3
    for store in STORES:
        group = [x for x in rows if names[x["store"]] == store]
        for row in group:
            style = rng.choice(["real", "%B %d, %Y", "%Y-%m-%d"])
            day = row["date"] if style == "real" else row["date"].strftime(style)
            note = rng.choices(["", "paid by card", "gift", "call client"], [85, 8, 4, 3])[0]
            values = [row["store"], row["product"], day, row["quantity"], row["price"],
                      row["total"], note or None, row["id"]]
            for c, value in enumerate(values, 1):
                sheet.cell(r, c, value)
            r += 1
        sheet.cell(r, 1, f"Subtotal {store}").font = Font(bold=True)
        sheet.cell(r, 6, round(sum(x["total"] for x in group), 2)).font = Font(bold=True)
        r += 1
    sheet.cell(r, 1, "Grand total").font = Font(bold=True)
    sheet.cell(r, 6, round(sum(x["total"] for x in rows), 2)).font = Font(bold=True)
    set_widths(sheet, [20, 20, 17, 7, 11, 11, 14, 10])
    notes = book.create_sheet("Notes")
    notes["A1"] = "Remember to ask Airport for the missing receipts"
    book.save(RAW / "sales_apr26_v2.xlsx")


def may(rows, review):
    """Store name in one merged cell, header repeated for every store, IDs without 'S-'."""
    used, rows = set(), messy(rows)
    for row in pick(rows, 2, used):
        row["quantity"] = row["total"] = None
        review[row["id"]] = "Quantity, unit price or total is missing"
    names = {i: s for s, options in STORE_VARIANTS.items() for i in options}
    book = Workbook()
    sheet = book.active
    sheet.title = "may"
    sheet["A1"] = "SALES MAY 2026"
    sheet.merge_cells("A1:G1")
    sheet["A1"].alignment = Alignment(horizontal="center")
    sheet["A1"].font = Font(bold=True, size=14)
    r = 3
    for store in STORES:
        write_header(sheet, r, ["Store", "Sale #", "Date", "Product", "Qty", "Unit Price", "Total"], "F8CBAD")
        start = r + 1
        group = [x for x in rows if names[x["store"]] == store]
        for r, row in enumerate(group, start):
            values = [None, int(row["id"][2:]), row["date"], row["product"], row["quantity"],
                      row["price"], row["total"]]
            for c, value in enumerate(values, 1):
                sheet.cell(r, c, value)
            sheet.cell(r, 3).number_format = "dd-mmm"
        sheet.cell(start, 1, store.upper()).alignment = Alignment(vertical="top")
        sheet.merge_cells(start_row=start, end_row=r, start_column=1, end_column=1)
        r += 2
    set_widths(sheet, [14, 9, 10, 20, 6, 10, 10])
    book.save(RAW / "May_2026.xlsx")


def june(rows, review):
    """Decimal commas, repeated rows, one ID used for two different sales."""
    used, rows = set(), messy(rows)
    insert_copies(rows, 14, used)
    first, second = pick(rows, 2, used)
    review[first["id"]] = "Same sale ID with different data"
    review[second["id"]] = None  # this ID never reaches the report
    second["id"] = first["id"]
    book = Workbook()
    sheet = book.active
    sheet.title = "Export"
    write_header(sheet, 1, ["Date", "Sale ID", "Store name", "Item", "Quantity", "Unit price", "Total"])
    for r, row in enumerate(rows, 2):
        sale_id = rng.choice([row["id"], row["id"].lower(), row["id"].replace("-", ""), f" {row['id']} "])
        values = [row["date"].strftime("%d.%m.%Y"), sale_id, row["store"], row["product"],
                  row["quantity"], money_eu(row["price"]), money_eu(row["total"])]
        for c, value in enumerate(values, 1):
            sheet.cell(r, c, value)
    set_widths(sheet, [12, 11, 16, 20, 9, 11, 11])
    book.save(RAW / "2026-06 report.xlsx")


def main():
    RAW.mkdir(parents=True, exist_ok=True)
    EXPECTED.mkdir(parents=True, exist_ok=True)
    sales, review = create_sales(), {}
    january(sales[1], review)
    february(sales[2], sales[1], review)
    march(sales[3], review)
    april(sales[4], review)
    may(sales[5], review)
    june(sales[6], review)

    with open(EXPECTED / "clean_sales.csv", "w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerow(["Sale ID", "Date", "Store", "Product", "Category", "Quantity", "Unit price", "Total"])
        for rows in sales.values():
            writer.writerows(r.values() for r in rows if r["id"] not in review)
    with open(EXPECTED / "rows_to_review.csv", "w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerow(["Sale ID", "Reason"])
        writer.writerows((i, reason) for i, reason in sorted(review.items()) if reason)
    print(f"Created 6 files in {RAW.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
