"""Build the Mini #6 workbook: every derived cell is a live formula.

Sheets: Guide · Products (20 SAMPLE products) · Orders (30 SAMPLE
orders, columns G–L are formulas) · Summary (COUNTIFS/SUMIFS tables
+ KPI formulas) · Formula Lab (10 techniques, each a live formula
with its expected result beside it, recomputed here from the CSVs).

openpyxl writes formulas, it does not evaluate them — so checks.py
recomputes every expected value in Python and verifies the formula
strings, rather than trusting cached values that do not exist.

Formula spelling matters (verified 2026-12-04 with a LibreOffice
24.2 recalc): the post-2007 "future" functions MUST be written with
the _xlfn. prefix or LibreOffice shows #NAME? — _xlfn.IFS,
_xlfn.CONCAT, _xlfn.XLOOKUP (that is also how Excel itself stores
them). SUMIFS / COUNTIFS / AVERAGEIFS are base functions since Excel
2007: write them PLAIN — the _xlfn. prefix BREAKS them in
LibreOffice. XLOOKUP has no LibreOffice support before 25.2, so the
Orders lookup columns use INDEX+MATCH (works in every engine) and
XLOOKUP is taught in the Formula Lab only.
"""

import csv
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "outputs" / "excel_formulas_lookups_SAMPLE.xlsx"
OUT.parent.mkdir(parents=True, exist_ok=True)

products = list(csv.DictReader(open(ROOT / "data" / "products_SAMPLE.csv")))
orders = list(csv.DictReader(open(ROOT / "data" / "orders_SAMPLE.csv")))
if not products or not orders:
    raise SystemExit("FAIL: products and orders CSVs must both have rows")
_ids = [p["product_id"] for p in products]
if len(set(_ids)) != len(_ids):
    raise SystemExit("FAIL: duplicate product_id in products CSV")
_unknown = sorted({o["product_id"] for o in orders} - set(_ids))
if _unknown:
    raise SystemExit(f"FAIL: orders reference unknown product_id(s): {_unknown}")
for _o in orders:
    if int(_o["qty"]) <= 0:
        raise SystemExit(f"FAIL: order {_o['order_id']} has qty <= 0")
for _p in products:
    if int(_p["unit_price"]) <= 0:
        raise SystemExit(f"FAIL: product {_p['product_id']} has price <= 0")
price = {p["product_id"]: int(p["unit_price"]) for p in products}
cat_of = {p["product_id"]: p["category"] for p in products}
name_of = {p["product_id"]: p["product"] for p in products}
supp_of = {p["product_id"]: p["supplier"] for p in products}
# Summary groups are derived from the data, never typed in: a new
# category or region in the CSVs gets its own Summary row.
CATEGORIES = sorted({p["category"] for p in products})
REGIONS = sorted({o["region"] for o in orders})


def disc(q):
    return 0.10 if q >= 10 else 0.05 if q >= 5 else 0.0


wb = Workbook()
guide = wb.active
guide.title = "Guide"
guide["A1"] = "Excel Advanced Formulas & Lookup Pack — SAMPLE"
guide["A1"].font = Font(bold=True, size=14)
guide_rows = [
    ("Sheet", "What it teaches"),
    ("Products", f"The lookup table: {len(products)} SAMPLE products with price, category, supplier."),
    ("Orders", f"{len(orders)} SAMPLE orders. Columns G–L are LIVE formulas — change a ProductID or Qty and the row recalculates. Lookups here use INDEX+MATCH so the sheet recalculates in every engine, including LibreOffice; XLOOKUP is taught in the Formula Lab."),
    ("Summary", "COUNTIFS / SUMIFS / AVERAGEIFS tables by category and region, plus KPI formulas over the Orders sheet."),
    ("Formula Lab", "10 techniques, each as a live formula with its expected result beside it. XLOOKUP is shown first; INDEX+MATCH and VLOOKUP are shown as the compatible alternatives."),
    ("Note", "XLOOKUP needs Microsoft 365 / Excel 2021+. INDEX+MATCH and VLOOKUP work in every version — that is why all three are taught."),
]
for i, (a, b) in enumerate(guide_rows, start=3):
    guide.cell(row=i, column=1, value=a).font = Font(bold=True)
    guide.cell(row=i, column=2, value=b)
guide.column_dimensions["A"].width = 16
guide.column_dimensions["B"].width = 110

prod = wb.create_sheet("Products")
prod.append(["ProductID", "Product", "Category", "Unit Price (PKR)", "Supplier"])
for p in products:
    prod.append([p["product_id"], p["product"], p["category"],
                 int(p["unit_price"]), p["supplier"]])
for col, w in zip("ABCDE", (12, 30, 16, 18, 18)):
    prod.column_dimensions[col].width = w

ord_ws = wb.create_sheet("Orders")
ord_ws.append(["OrderID", "Date", "ProductID", "Qty", "Customer", "Region",
               "Product (INDEX+MATCH)", "Unit Price (INDEX+MATCH)", "Line Total",
               "Category (INDEX+MATCH)", "Discount % (IFS)", "Net Total"])
for i, o in enumerate(orders, start=2):
    ord_ws.cell(row=i, column=1, value=o["order_id"])
    y, m, d = (int(x) for x in o["date"].split("-"))
    date_cell = ord_ws.cell(row=i, column=2, value=date(y, m, d))
    date_cell.number_format = "yyyy-mm-dd"
    ord_ws.cell(row=i, column=3, value=o["product_id"])
    ord_ws.cell(row=i, column=4, value=int(o["qty"]))
    ord_ws.cell(row=i, column=5, value=o["customer"])
    ord_ws.cell(row=i, column=6, value=o["region"])
    ord_ws.cell(row=i, column=7, value=f'=INDEX(Products!$B:$B,MATCH(C{i},Products!$A:$A,0))')
    ord_ws.cell(row=i, column=8, value=f'=INDEX(Products!$D:$D,MATCH(C{i},Products!$A:$A,0))')
    ord_ws.cell(row=i, column=9, value=f'=D{i}*H{i}')
    ord_ws.cell(row=i, column=10, value=f'=INDEX(Products!$C:$C,MATCH(C{i},Products!$A:$A,0))')
    ord_ws.cell(row=i, column=11, value=f'=_xlfn.IFS(D{i}>=10,0.1,D{i}>=5,0.05,TRUE,0)')
    ord_ws.cell(row=i, column=12, value=f'=I{i}*(1-K{i})')
for col, w in zip("ABCDEFGHIJKL", (10, 12, 11, 6, 16, 16, 28, 18, 12, 18, 14, 12)):
    ord_ws.column_dimensions[col].width = w

summ = wb.create_sheet("Summary")
summ["A1"] = "KPIs (all live formulas over Orders)"
summ["A1"].font = Font(bold=True)
kpis = [
    ("Total orders", "=COUNTA(Orders!A:A)-1"),
    ("Gross line total (PKR)", "=SUM(Orders!I:I)"),
    ("Net total after discounts (PKR)", "=SUM(Orders!L:L)"),
    ("Average net order value (PKR)", "=AVERAGE(Orders!L:L)"),
    ("Largest single line (PKR)", "=MAX(Orders!I:I)"),
    ("Orders with a discount", '=COUNTIF(Orders!K:K,">0")'),
]
for i, (label, formula) in enumerate(kpis, start=2):
    summ.cell(row=i, column=1, value=label)
    summ.cell(row=i, column=2, value=formula)
r = 9
summ.cell(row=r, column=1, value="By category").font = Font(bold=True)
summ.cell(row=r, column=2, value="Orders")
summ.cell(row=r, column=3, value="Gross (PKR)")
summ.cell(row=r, column=4, value="Net (PKR)")
for j, c in enumerate(CATEGORIES):
    row = r + 1 + j
    summ.cell(row=row, column=1, value=c)
    summ.cell(row=row, column=2, value=f'=COUNTIFS(Orders!J:J,A{row})')
    summ.cell(row=row, column=3, value=f'=SUMIFS(Orders!I:I,Orders!J:J,A{row})')
    summ.cell(row=row, column=4, value=f'=SUMIFS(Orders!L:L,Orders!J:J,A{row})')
r2 = r + 2 + len(CATEGORIES)
summ.cell(row=r2, column=1, value="By region").font = Font(bold=True)
summ.cell(row=r2, column=2, value="Orders")
summ.cell(row=r2, column=3, value="Gross (PKR)")
for j, reg in enumerate(REGIONS):
    row = r2 + 1 + j
    summ.cell(row=row, column=1, value=reg)
    summ.cell(row=row, column=2, value=f'=COUNTIFS(Orders!F:F,A{row})')
    summ.cell(row=row, column=3, value=f'=SUMIFS(Orders!I:I,Orders!F:F,A{row})')
summ.column_dimensions["A"].width = 34
summ.column_dimensions["B"].width = 14
summ.column_dimensions["C"].width = 16
summ.column_dimensions["D"].width = 16

lab = wb.create_sheet("Formula Lab")
lab.append(["Technique", "What it does", "Live example (formula)", "Expected result"])
_lab_pid = orders[0]["product_id"]
_lab_cat = cat_of[_lab_pid]
_lab_region = orders[0]["region"]
_lab_cat_orders = [o for o in orders if cat_of[o["product_id"]] == _lab_cat]
gross_groc = sum(price[o["product_id"]] * int(o["qty"]) for o in _lab_cat_orders)
clifton_n = sum(1 for o in orders if o["region"] == _lab_region)
avg_groc_net = sum(price[o["product_id"]] * int(o["qty"]) * (1 - disc(int(o["qty"])))
                     for o in _lab_cat_orders) / len(_lab_cat_orders)
_q0 = int(orders[0]["qty"])
_size0 = "Bulk" if _q0 >= 10 else "Medium" if _q0 >= 5 else "Small"
lab_rows = [
    ("XLOOKUP", "Find a product name from its ID",
     f'=_xlfn.XLOOKUP("{_lab_pid}",Products!$A:$A,Products!$B:$B)', name_of[_lab_pid]),
    ("INDEX + MATCH", "Find a price from its ID (works in old Excel too)",
     f'=INDEX(Products!$D:$D,MATCH("{_lab_pid}",Products!$A:$A,0))', price[_lab_pid]),
    ("VLOOKUP", "Find a supplier from its ID (exact match)",
     f'=VLOOKUP("{_lab_pid}",Products!$A:$E,5,FALSE)', supp_of[_lab_pid]),
    ("SUMIFS", "Total gross sales for one category only",
     f'=SUMIFS(Orders!$I:$I,Orders!$J:$J,"{_lab_cat}")', gross_groc),
    ("COUNTIFS", "Count orders from one region only",
     f'=COUNTIFS(Orders!$F:$F,"{_lab_region}")', clifton_n),
    ("IFS", "Discount rate for a bulk quantity of 12",
     "=_xlfn.IFS(12>=10,0.1,12>=5,0.05,TRUE,0)", 0.1),
    ("IF (nested)", f"Size label for the first order's quantity ({_q0})",
     '=IF(Orders!D2>=10,"Bulk",IF(Orders!D2>=5,"Medium","Small"))', _size0),
    ("AVERAGEIFS", f"Average net value of {_lab_cat} orders",
     f'=AVERAGEIFS(Orders!$L:$L,Orders!$J:$J,"{_lab_cat}")', round(avg_groc_net, 2)),
    ("TEXT", "Format a date as text",
     '=TEXT(DATE(2026,10,1),"dd-mmm-yyyy")', "01-Oct-2026"),
    ("CONCAT", "Join order ID and product name",
     '=_xlfn.CONCAT(Orders!A2," - ",Orders!G2)',
     f"{orders[0]['order_id']} - {name_of[_lab_pid]}"),
]
for row in lab_rows:
    lab.append(list(row))
lab.column_dimensions["A"].width = 16
lab.column_dimensions["B"].width = 44
lab.column_dimensions["C"].width = 62
lab.column_dimensions["D"].width = 34

wb.save(OUT)
print(f"Wrote {OUT} ({OUT.stat().st_size:,} bytes)")
print(f"Gross {sum(price[o['product_id']] * int(o['qty']) for o in orders):,} | "
      f"{_lab_cat} gross {gross_groc:,} | {_lab_region} orders {clifton_n} | "
      f"Avg {_lab_cat} net {round(avg_groc_net, 2)}")
