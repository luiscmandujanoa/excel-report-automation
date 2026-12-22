# Excel report automation with Python

Many businesses build their monthly report by copying and pasting from Excel files that never look the same.
This project replaces that work with one command. It **reads all the monthly files, cleans them and creates one Excel report** with totals and charts.

**Tools:** Python (pandas, openpyxl, XlsxWriter), Excel

> The company, Brightleaf Home, and all the data are fictional. I created the messy files for this project.

![Six messy files and one clean report](images/00_cover.png)

## Before

Six monthly sales files, from January to June 2026. Each one has different problems:

| File | Problems |
|---|---|
| `sales_january_2026.xlsx` | Title rows on top, a total row at the end, empty cells |
| `Feb 2026 sales.xlsx` | One sheet per store, dates saved as text, sales repeated from January |
| `03-2026 SALES final.xlsx` | Numbers and dates saved as text, empty rows, repeated rows |
| `sales_apr26_v2.xlsx` | Different column order, subtotals between the sales, three date formats |
| `May_2026.xlsx` | Merged cells, headers repeated for each store, sale IDs in another format |
| `2026-06 report.xlsx` | Decimal commas (`74,50`), repeated rows, one ID used for two sales |

Store and product names are also written in many ways, such as `downtown`, `Down town` and `Downtown Store`.

![Four of the original files](images/01_before.png)

## After

One file, [`output/sales_report.xlsx`](output/sales_report.xlsx), with six sheets:

| Sheet | What it shows |
|---|---|
| Summary | Main numbers, sales by month and by store, two charts |
| Store by month | Sales of each store in each month |
| Products | Sales by product and by category |
| Rows to review | Sales with a problem that a person must solve |
| Cleaning log | What the script did with each file |
| Clean data | All the clean sales in one table |

![Summary sheet of the report](images/02_after.png)

The totals are Excel formulas, so you can click on a number and see where it comes from.

### Some sales, before and after

| Original values | In the report |
|---|---|
| `S-10365`, `03/01/2026`, `downtown`, `$149.00` as text | S-10365, 2026-03-01, Downtown, 149.00 |
| `S11068`, `01.06.2026`, `Air port`, `Chair, Lounge`, `259,00` | S-11068, 2026-06-01, Airport, Lounge Chair, 259.00 |
| `10805`, `DOWNTOWN`, `DOWN PILLOW`, `34.9` | S-10805, 2026-05-01, Downtown, Down Pillow, 34.90 |

## Results

| | Rows |
|---|---|
| Sales rows read | 1,335 |
| Repeated rows removed | 29 |
| Rows to review | 10 |
| **Clean rows in the report** | **1,296** |

- Every row has a place: 1,296 + 29 + 10 = 1,335.
- The sample files have a known correct answer. The script `03_check_result.py` compares the report with it, and all the clean sales match.

## Main decisions

- **The script does not guess.** If a store is missing or a total is wrong, the row goes to "Rows to review" with the file, the row number and the reason. It is not in the totals.
- **It calculates a missing value only when the other two are there.** For example, total = quantity x unit price.
- **The month of the file solves unclear dates.** `03/04/2026` is March 4 in the March file and April 3 in the April file.
- **New names do not need code.** The user adds them to `config/names.xlsx`.
- **Returns** have a negative quantity and reduce the sales.

## Run it

You need Python 3.11 or later. Open PowerShell in the project folder.

**1. Create a virtual environment.** You only need to do this once:

```powershell
py -m venv .venv
```

**2. Activate it.** Do this every time you open a new PowerShell window. You will see `(.venv)` at the start of the line:

```powershell
.\.venv\Scripts\Activate.ps1
```

If PowerShell blocks the script, run this command and activate again:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned
```

**3. Install the libraries.** You only need to do this once:

```powershell
python -m pip install -r requirements.txt
```

**4. Create the report.** Close `sales_report.xlsx` first if it is open:

```powershell
python python/02_build_report.py
```

**5. Check the result** (optional, only for the original sample files):

```powershell
python python/03_check_result.py
```

**6. Deactivate the environment** when you finish:

```powershell
deactivate
```

### Add a new month

Put the new file in `data/raw` and run step 4 again. The file name needs the month and the year, for example `Sales July 2026.xlsx`.

## Files

- `python/01_create_sample_files.py` creates the messy files. You do not need to run it. It replaces the six files in `data/raw`.
- `python/02_build_report.py` reads and cleans the files.
- `python/report_excel.py` writes the Excel report.
- `python/03_check_result.py` compares the report with the correct answer.
- `config/names.xlsx` has the accepted names of columns, stores and products.

## Limits

- It reads `.xlsx` files. Older `.xls` files must be saved as `.xlsx` first.
- It was built for this type of sales file. Another business needs its own columns and rules.
