"""Write the final Excel report. 02_build_report.py uses this file.

The totals are real Excel formulas, so the client can click on a number and see
where it comes from. Python also saves the result of each formula, so the
numbers appear in email and phone previews too.
"""

import pandas as pd
import xlsxwriter

INK, GRAY, LINE, BLUE = "#1A1A1A", "#666666", "#D9DDE3", "#247CE0"
MONEY, MONEY_0, WHOLE, PERCENT = "$#,##0.00", "$#,##0", "#,##0", "0.0%"
DATA_COLUMNS = ["Sale ID", "Date", "Store", "Product", "Category", "Quantity", "Unit price", "Total", "File"]


class Report:
    def __init__(self, path):
        self.book = xlsxwriter.Workbook(path, {"default_date_format": "yyyy-mm-dd"})
        self.formats = {}

    def style(self, **options):
        key = tuple(sorted(options.items()))
        if key not in self.formats:
            base = {"font_name": "Arial", "font_size": 10, "font_color": INK, "valign": "vcenter"}
            self.formats[key] = self.book.add_format({**base, **options})
        return self.formats[key]

    def sheet(self, name, title, subtitle, widths):
        sheet = self.book.add_worksheet(name)
        sheet.hide_gridlines(2)
        for column, width in enumerate(widths):
            sheet.set_column(column, column, width, self.style())
        sheet.set_row(0, 28)
        sheet.write(0, 0, title, self.style(bold=True, font_size=16))
        sheet.write(1, 0, subtitle, self.style(font_color=GRAY))
        sheet.set_landscape()
        sheet.fit_to_pages(1, 0)
        return sheet

    def header(self, sheet, row, names, text_columns=1):
        for column, name in enumerate(names):
            sheet.write(row, column, name, self.style(
                bold=True, font_color="#FFFFFF", bg_color="#1F2937", text_wrap=True,
                align="left" if column < text_columns else "right"))


def between(month):
    """SUMIFS condition for one month. 'month' is the cell with its first day."""
    return f'Sales[Date],">="&{month},Sales[Date],"<"&EDATE({month},1)'


def write_summary(report, clean, review_count, months):
    period = f"{months[0]:%B %Y} to {months[-1]:%B %Y}"
    sheet = report.sheet("Summary", "Sales report", period, [22, 15, 15, 15, 15, 3, 14, 14, 14, 14])
    by_month = clean.groupby("Month")
    total, units = clean["Total"].sum(), clean["Quantity"].sum()

    # Main numbers
    cards = [("Total sales", "=SUM(Sales[Total])", total, MONEY_0),
             ("Units sold", "=SUM(Sales[Quantity])", units, WHOLE),
             ("Transactions", "=COUNTA(Sales[Sale ID])", len(clean), WHOLE),
             ("Average sale", "=SUM(Sales[Total])/COUNTA(Sales[Sale ID])", total / len(clean), MONEY),
             ("Rows to review", "", review_count, WHOLE)]
    sheet.set_row(4, 28)
    for column, (label, formula, value, number) in enumerate(cards):
        big = report.style(bold=True, font_size=16, num_format=number, align="left", bottom=1, bottom_color=LINE)
        sheet.write(3, column, label, report.style(font_color=GRAY, top=1, top_color=LINE))
        if formula:
            sheet.write_formula(4, column, formula, big, value)
        else:
            sheet.write(4, column, value, big)

    # Sales by month
    sheet.write(6, 0, "Sales by month", report.style(bold=True, font_size=12))
    report.header(sheet, 7, ["Month", "Sales", "Change", "Units", "Transactions"])
    first, previous = 8, None
    for i, month in enumerate(months):
        r, cell = first + i, f"$A{first + i + 1}"
        group = by_month.get_group(month) if month in by_month.groups else clean.iloc[0:0]
        sales = group["Total"].sum()
        sheet.write_datetime(r, 0, month, report.style(num_format="mmm yyyy", align="left"))
        sheet.write_formula(r, 1, f"=SUMIFS(Sales[Total],{between(cell)})", report.style(num_format=MONEY_0), sales)
        if previous:
            sheet.write_formula(r, 2, f'=IF(B{r}=0,"",B{r + 1}/B{r}-1)',
                                report.style(num_format="+0.0%;-0.0%;0.0%"), sales / previous - 1)
        else:
            sheet.write(r, 2, "-", report.style(align="right", font_color=GRAY))
        sheet.write_formula(r, 3, f"=SUMIFS(Sales[Quantity],{between(cell)})", report.style(num_format=WHOLE), group["Quantity"].sum())
        sheet.write_formula(r, 4, f"=COUNTIFS({between(cell)})", report.style(num_format=WHOLE), len(group))
        previous = sales
    last = first + len(months) - 1
    bold = dict(bold=True, top=1, top_color=INK)
    sheet.write(last + 1, 0, "Total", report.style(**bold))
    sheet.write_formula(last + 1, 1, f"=SUM(B{first + 1}:B{last + 1})", report.style(num_format=MONEY_0, **bold), total)
    sheet.write(last + 1, 2, "", report.style(**bold))
    sheet.write_formula(last + 1, 3, f"=SUM(D{first + 1}:D{last + 1})", report.style(num_format=WHOLE, **bold), units)
    sheet.write_formula(last + 1, 4, f"=SUM(E{first + 1}:E{last + 1})", report.style(num_format=WHOLE, **bold), len(clean))

    # Sales by store
    top = last + 4
    sheet.write(top - 1, 0, "Sales by store", report.style(bold=True, font_size=12))
    write_ranking(report, sheet, top, "Store", clean, total)

    add_chart(report, sheet, "column", "Sales by month", "Summary", first, last, 0, 1, "G7", "mmm")
    stores = clean["Store"].nunique()
    add_chart(report, sheet, "bar", "Sales by store", "Summary", top + 1, top + stores, 0, 1, "G22")


def write_ranking(report, sheet, top, field, clean, total):
    """Table with sales, share and units, from the highest to the lowest."""
    report.header(sheet, top, [field, "Sales", "Share", "Units"])
    ranking = clean.groupby(field)[["Total", "Quantity"]].sum().sort_values("Total", ascending=False)
    for r, (name, values) in enumerate(ranking.iterrows(), top + 1):
        cell = f"$A{r + 1}"
        sheet.write(r, 0, name, report.style())
        sheet.write_formula(r, 1, f"=SUMIFS(Sales[Total],Sales[{field}],{cell})", report.style(num_format=MONEY_0), values["Total"])
        sheet.write_formula(r, 2, f"=B{r + 1}/SUM(Sales[Total])", report.style(num_format=PERCENT), values["Total"] / total)
        sheet.write_formula(r, 3, f"=SUMIFS(Sales[Quantity],Sales[{field}],{cell})", report.style(num_format=WHOLE), values["Quantity"])
    return len(ranking)


def add_chart(report, sheet, kind, title, source, first, last, names, values, place, date_format=None):
    chart = report.book.add_chart({"type": kind})
    chart.add_series({"categories": [source, first, names, last, names],
                      "values": [source, first, values, last, values],
                      "fill": {"color": BLUE}, "gap": 60,
                      "data_labels": {"value": True, "num_format": '$#,##0.0,"K"',
                                      "font": {"name": "Arial", "size": 9, "color": INK}}})
    font = {"name": "Arial", "size": 9, "color": GRAY}
    category = {"num_font": font, "line": {"color": LINE}, "major_tick_mark": "none"}
    if date_format:
        category.update({"num_format": date_format, "text_axis": True})
    amounts = {"visible": False, "major_gridlines": {"visible": False}, "min": 0}
    if kind == "bar":  # bar charts have the names on the vertical axis
        category["reverse"] = True
        chart.set_y_axis(category)
        chart.set_x_axis(amounts)
    else:
        chart.set_x_axis(category)
        chart.set_y_axis(amounts)
    chart.set_title({"name": title, "overlay": False, "layout": {"x": 0.02, "y": 0.03},
                     "name_font": {"name": "Arial", "size": 12, "color": INK}})
    chart.set_legend({"none": True})
    chart.set_chartarea({"border": {"color": LINE}})
    chart.set_size({"width": 470, "height": 285 if kind == "column" else 220})
    sheet.insert_chart(place, chart)


def write_store_by_month(report, clean, months):
    stores = clean.groupby("Store")["Total"].sum().sort_values(ascending=False).index
    sheet = report.sheet("Store by month", "Sales by store and month", "US dollars", [16] + [13] * (len(stores) + 1))
    report.header(sheet, 3, ["Month", *stores, "Total"])
    table = clean.pivot_table(index="Month", columns="Store", values="Total", aggfunc="sum", fill_value=0)
    table = table.reindex(index=months, columns=stores, fill_value=0)
    end = xlsxwriter.utility.xl_col_to_name(len(stores))
    for r, month in enumerate(months, 4):
        sheet.write_datetime(r, 0, month, report.style(num_format="mmm yyyy", align="left"))
        for c, store in enumerate(stores, 1):
            letter = xlsxwriter.utility.xl_col_to_name(c)
            formula = f"=SUMIFS(Sales[Total],Sales[Store],{letter}$4,{between(f'$A{r + 1}')})"
            sheet.write_formula(r, c, formula, report.style(num_format=MONEY_0), table.loc[month, store])
        sheet.write_formula(r, len(stores) + 1, f"=SUM(B{r + 1}:{end}{r + 1})",
                            report.style(num_format=MONEY_0, bold=True), table.loc[month].sum())
    last = 4 + len(months)
    bold = dict(bold=True, top=1, top_color=INK)
    sheet.write(last, 0, "Total", report.style(**bold))
    for c, value in enumerate([*table.sum(), table.to_numpy().sum()], 1):
        letter = xlsxwriter.utility.xl_col_to_name(c)
        sheet.write_formula(last, c, f"=SUM({letter}5:{letter}{last})", report.style(num_format=MONEY_0, **bold), value)


def write_products(report, clean):
    sheet = report.sheet("Products", "Sales by product", "US dollars", [22, 14, 12, 12])
    total = clean["Total"].sum()
    count = write_ranking(report, sheet, 3, "Product", clean, total)
    write_ranking(report, sheet, count + 6, "Category", clean, total)


def write_clean_data(report, clean):
    """One table with all the clean sales. The formulas in the report read this table."""
    sheet = report.book.add_worksheet("Clean data")
    formats = {"Date": "yyyy-mm-dd", "Quantity": WHOLE, "Unit price": MONEY, "Total": MONEY}
    for column, (name, width) in enumerate(zip(DATA_COLUMNS, [11, 12, 13, 20, 13, 11, 12, 12, 26])):
        cell_format = report.style(num_format=formats.get(name, "General"))
        sheet.set_column(column, column, width, cell_format)
        for row, value in enumerate(clean[name], 1):
            if name == "Date":
                sheet.write_datetime(row, column, value, cell_format)
            else:
                sheet.write(row, column, value, cell_format)
    sheet.add_table(0, 0, len(clean), len(DATA_COLUMNS) - 1, {
        "name": "Sales", "style": "Table Style Light 1",
        "columns": [{"header": name} for name in DATA_COLUMNS]})
    sheet.freeze_panes(1, 0)


def write_review(report, review):
    sheet = report.sheet("Rows to review", "Rows to review",
                         "These rows are not in the totals. Correct them in the original file and run the script again.",
                         [26, 13, 8, 44, 85])
    report.header(sheet, 3, ["File", "Sheet", "Row", "Problem", "Original values"], 5)
    left = report.style(align="left")
    for r, row in enumerate(review.itertuples(), 4):
        for c, value in enumerate([row.File, row.Sheet, row.Row, row.Problem, row.Original]):
            sheet.write(r, c, value, left)
    if review.empty:
        sheet.write(4, 0, "Nothing to review.", left)


def write_log(report, log, fixes):
    sheet = report.sheet("Cleaning log", "Cleaning log", "What the script did with each file",
                         [42, 12, 12, 12, 12, 12, 12, 12])
    names = ["Sales rows", "Repeated rows", "Rows to review", "Clean rows"]
    extra = ["Titles and headers", "Total rows"]
    report.header(sheet, 3, ["File", *names, "Check", *extra])
    number = report.style(num_format=WHOLE)
    for r, row in enumerate(log.to_dict("records"), 4):
        sheet.write(r, 0, row["File"], report.style())
        for c, name in enumerate(names, 1):
            sheet.write(r, c, row[name], number)
        ok = row["Sales rows"] == row["Repeated rows"] + row["Rows to review"] + row["Clean rows"]
        sheet.write_formula(r, 5, f'=IF(B{r + 1}=SUM(C{r + 1}:E{r + 1}),"OK","Error")',
                            report.style(align="right"), "OK" if ok else "Error")
        for c, name in enumerate(extra, 6):
            sheet.write(r, c, row[name], number)
    last = 4 + len(log)
    bold = dict(bold=True, top=1, top_color=INK)
    sheet.write(last, 0, "Total", report.style(**bold))
    for c, name in enumerate([*names, None, *extra], 1):
        if name is None:
            sheet.write(last, c, "", report.style(**bold))
            continue
        letter = xlsxwriter.utility.xl_col_to_name(c)
        sheet.write_formula(last, c, f"=SUM({letter}5:{letter}{last})",
                            report.style(num_format=WHOLE, **bold), int(log[name].sum()))
    note = "Check is OK when sales rows = repeated rows + rows to review + clean rows."
    sheet.write(last + 1, 0, note, report.style(font_color=GRAY))

    report.header(sheet, last + 3, ["Automatic correction", "Times"])
    for r, (name, count) in enumerate(fixes.most_common(), last + 4):
        sheet.write(r, 0, name, report.style())
        sheet.write(r, 1, count, number)


def write_report(path, clean, review, log, fixes):
    clean = clean.sort_values(["Date", "Sale ID"]).copy()
    clean["Date"] = pd.to_datetime(clean["Date"])
    clean["Month"] = clean["Date"].dt.to_period("M").dt.to_timestamp()
    months = list(pd.date_range(clean["Month"].min(), clean["Month"].max(), freq="MS"))

    report = Report(path)
    write_summary(report, clean, len(review), months)
    write_store_by_month(report, clean, months)
    write_products(report, clean)
    write_review(report, review)
    write_log(report, log, fixes)
    write_clean_data(report, clean)
    report.book.close()
