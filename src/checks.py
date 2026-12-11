"""Checks for Mini #6 (run: python3 src/checks.py).

openpyxl does not evaluate formulas, so these checks do two things:
(1) verify the right formula string sits in every derived cell, and
(2) recompute every expected value in Python from the CSVs and check
it against the Formula Lab's Expected column and the Summary logic.
Plus a LibreOffice recalc (7 checks) proving the formulas actually
COMPUTE the README numbers in a real spreadsheet engine. The recalc
checks skip cleanly when LibreOffice is not installed.

One documented engine limit: LibreOffice before 25.2 has no XLOOKUP,
so the single Formula Lab XLOOKUP example cell shows #NAME? there
(Excel 365 computes it). The recalc checks accept either outcome for
that one cell — and no other error cell anywhere.
"""

import csv
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
XLSX = ROOT / "outputs" / "excel_formulas_lookups_SAMPLE.xlsx"

passed = failed = 0


def check(name, cond, detail=""):
    global passed, failed
    if cond:
        passed += 1
        print(f"PASS: {name}")
    else:
        failed += 1
        print(f"FAIL: {name} {detail}")


products = list(csv.DictReader(open(ROOT / "data" / "products_SAMPLE.csv")))
orders = list(csv.DictReader(open(ROOT / "data" / "orders_SAMPLE.csv")))
price = {p["product_id"]: int(p["unit_price"]) for p in products}
cat_of = {p["product_id"]: p["category"] for p in products}


def disc(q):
    return 0.10 if q >= 10 else 0.05 if q >= 5 else 0.0


wb = load_workbook(XLSX)
check("5 sheets in order",
      wb.sheetnames == ["Guide", "Products", "Orders", "Summary", "Formula Lab"],
      str(wb.sheetnames))
prod, ord_ws, summ, lab = wb["Products"], wb["Orders"], wb["Summary"], wb["Formula Lab"]
check("20 products + header", prod.max_row == 21)
check("30 orders + header", ord_ws.max_row == 31)
check("Orders row 2: INDEX+MATCH product", ord_ws["G2"].value == "=INDEX(Products!$B:$B,MATCH(C2,Products!$A:$A,0))", str(ord_ws["G2"].value))
check("Orders row 2: INDEX+MATCH price", ord_ws["H2"].value == "=INDEX(Products!$D:$D,MATCH(C2,Products!$A:$A,0))")
check("Orders row 2: line total formula", ord_ws["I2"].value == "=D2*H2")
check("Orders row 2: INDEX+MATCH category", ord_ws["J2"].value == "=INDEX(Products!$C:$C,MATCH(C2,Products!$A:$A,0))")
check("Orders row 2: IFS discount", ord_ws["K2"].value == "=_xlfn.IFS(D2>=10,0.1,D2>=5,0.05,TRUE,0)")
check("Orders row 2: net total formula", ord_ws["L2"].value == "=I2*(1-K2)")
check("every Orders row carries all 6 formulas",
      all(ord_ws.cell(row=i, column=c).value
          and str(ord_ws.cell(row=i, column=c).value).startswith("=")
          for i in range(2, 32) for c in range(7, 13)))
check("Summary KPI: gross = SUM(Orders!I:I)", summ["B3"].value == "=SUM(Orders!I:I)", str(summ["B3"].value))
check("Summary KPI: net = SUM(Orders!L:L)", summ["B4"].value == "=SUM(Orders!L:L)")
check("Summary category rows use SUMIFS",
      all("SUMIFS" in str(summ.cell(row=r, column=3).value) for r in range(10, 15)))
check("Summary region rows use COUNTIFS",
      all("COUNTIFS" in str(summ.cell(row=r, column=2).value) for r in range(17, 21)))
gross = sum(price[o["product_id"]] * int(o["qty"]) for o in orders)
net = sum(price[o["product_id"]] * int(o["qty"]) * (1 - disc(int(o["qty"]))) for o in orders)
check("gross line total PKR 125,180", gross == 125180, str(gross))
check("net total PKR 119,596.50", abs(net - 119596.50) < 0.01, str(net))
check("discounted orders = 12", sum(1 for o in orders if disc(int(o["qty"])) > 0) == 12)
check("Groceries gross PKR 46,020",
      sum(price[o["product_id"]] * int(o["qty"]) for o in orders
          if cat_of[o["product_id"]] == "Groceries") == 46020)
check("Lab: 10 techniques + header", lab.max_row == 11)
lab_expected = {lab.cell(row=i, column=1).value: lab.cell(row=i, column=4).value
                for i in range(2, 12)}
check("Lab XLOOKUP expects Washing Powder 3kg",
      lab_expected.get("XLOOKUP") == "Washing Powder 3kg")
check("Lab INDEX+MATCH expects 1250", lab_expected.get("INDEX + MATCH") == 1250)
check("Lab VLOOKUP expects CleanHome Ltd", lab_expected.get("VLOOKUP") == "CleanHome Ltd")
check("Lab SUMIFS expects Household gross 25790",
      lab_expected.get("SUMIFS") == 25790)
check("Lab COUNTIFS expects Saddar count",
      lab_expected.get("COUNTIFS") == sum(1 for o in orders if o["region"] == "Saddar"))
check("Lab AVERAGEIFS expects 4016.58", lab_expected.get("AVERAGEIFS") == 4016.58)
check("Summary category rows cover every product category",
      {summ.cell(row=r, column=1).value for r in range(10, 15)}
      == {p["category"] for p in products})
check("Summary region rows cover every order region",
      {summ.cell(row=r, column=1).value for r in range(17, 21)}
      == {o["region"] for o in orders})
check("Lab CONCAT expects ORD-001 - Washing Powder 3kg",
      lab_expected.get("CONCAT") == "ORD-001 - Washing Powder 3kg")
check("Lab IFS expects 0.1 for quantity 12",
      lab_expected.get("IFS") == 0.1)
check("Lab IF (nested) expects Small for quantity 4",
      lab_expected.get("IF (nested)") == "Small")
check("Lab TEXT expects 01-Oct-2026",
      lab_expected.get("TEXT") == "01-Oct-2026")
check("Lab formulas are live (all start with =)",
      all(str(lab.cell(row=i, column=3).value).startswith("=") for i in range(2, 12)))
check("workbook file is non-trivial", XLSX.stat().st_size > 8000)

# --- LibreOffice recalc: prove the formulas COMPUTE the numbers ---
# The checks above only prove the right formula STRING sits in each
# cell. Recalculating with LibreOffice proves a real engine returns
# the README numbers. Skips cleanly when LibreOffice is not
# installed; retries the conversion once on a bad conversion and
# records a FAIL instead of crashing.
name_of = {p["product_id"]: p["product"] for p in products}
supp_of = {p["product_id"]: p["supplier"] for p in products}


def recalc_workbook():
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print("SKIP: libreoffice recalc (soffice not installed)")
        return None
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / "in" / XLSX.name
        src.parent.mkdir()
        shutil.copyfile(XLSX, src)
        outdir = Path(tmp) / "out"
        outdir.mkdir()
        for attempt in (1, 2):
            try:
                subprocess.run(
                    [soffice, "--headless", "--convert-to", "xlsx",
                     "--outdir", str(outdir), str(src)],
                    check=True, capture_output=True, timeout=180)
                return load_workbook(outdir / XLSX.name, data_only=True)
            except Exception as exc:  # retry once, then FAIL (never crash)
                if attempt == 2:
                    check("libreoffice recalc produced a readable workbook",
                          False, f"{type(exc).__name__}: {exc}")
                    return None
    return None


def close(a, b, tol=0.01):
    return a is not None and abs(a - b) < tol


rw = recalc_workbook()
if rw is not None:
    rsm = rw["Summary"]
    kpis = [rsm.cell(row=r, column=2).value for r in range(2, 8)]
    check("recalc: Summary KPIs",
          kpis[0] == 30 and kpis[1] == 125180 and close(kpis[2], 119596.50)
          and close(kpis[3], 119596.50 / 30) and kpis[4] == 19600
          and kpis[5] == 12,
          f"got {kpis}")
    cat_rows = [[rsm.cell(row=r, column=c).value for c in (1, 2, 3, 4)]
                for r in range(10, 15)]
    exp_cat = [[c,
                sum(1 for o in orders if cat_of[o["product_id"]] == c),
                sum(price[o["product_id"]] * int(o["qty"]) for o in orders
                    if cat_of[o["product_id"]] == c),
                round(sum(price[o["product_id"]] * int(o["qty"])
                          * (1 - disc(int(o["qty"]))) for o in orders
                          if cat_of[o["product_id"]] == c), 2)]
               for c in [summ.cell(row=r, column=1).value
                         for r in range(10, 15)]]
    check("recalc: category table",
          all(cr[0] == er[0] and cr[1] == er[1] and cr[2] == er[2]
              and close(cr[3], er[3]) for cr, er in zip(cat_rows, exp_cat)),
          f"got {cat_rows}")
    reg_rows = [[rsm.cell(row=r, column=c).value for c in (1, 2, 3)]
                for r in range(17, 21)]
    exp_reg = [[reg,
                sum(1 for o in orders if o["region"] == reg),
                sum(price[o["product_id"]] * int(o["qty"]) for o in orders
                    if o["region"] == reg)]
               for reg in [summ.cell(row=r, column=1).value
                           for r in range(17, 21)]]
    check("recalc: region table", reg_rows == exp_reg, f"got {reg_rows}")
    rord = rw["Orders"]
    rows_ok = True
    rows_bad = []
    for i, o in enumerate(orders, start=2):
        q = int(o["qty"])
        line = price[o["product_id"]] * q
        exp = [name_of[o["product_id"]], price[o["product_id"]], line,
               cat_of[o["product_id"]], disc(q), line * (1 - disc(q))]
        got = [rord.cell(row=i, column=c).value for c in range(7, 13)]
        if not (got[0] == exp[0] and got[1] == exp[1] and got[2] == exp[2]
                and got[3] == exp[3] and close(got[4], exp[4])
                and close(got[5], exp[5])):
            rows_ok = False
            rows_bad.append((i, got, exp))
    check("recalc: all 30 Orders rows G-L match the CSVs", rows_ok,
          str(rows_bad[:3]))
    rlab = rw["Formula Lab"]
    _lab_cat = cat_of[orders[0]["product_id"]]
    groc_gross = sum(price[o["product_id"]] * int(o["qty"]) for o in orders
                   if cat_of[o["product_id"]] == _lab_cat)
    groc_net = [price[o["product_id"]] * int(o["qty"])
                * (1 - disc(int(o["qty"]))) for o in orders
                if cat_of[o["product_id"]] == _lab_cat]
    q0 = int(orders[0]["qty"])
    exp_lab = {
        "INDEX + MATCH": price["PR-04"],
        "VLOOKUP": supp_of["PR-04"],
        "SUMIFS": groc_gross,
        "COUNTIFS": sum(1 for o in orders if o["region"] == orders[0]["region"]),
        "IFS": 0.1,
        "IF (nested)": "Bulk" if q0 >= 10 else "Medium" if q0 >= 5 else "Small",
        "AVERAGEIFS": round(sum(groc_net) / len(groc_net), 2),
        "TEXT": "01-Oct-2026",
        "CONCAT": f"{orders[0]['order_id']} - {name_of[orders[0]['product_id']]}",
    }
    lab_ok = True
    lab_bad = []
    for r in range(3, 12):
        tech = rlab.cell(row=r, column=1).value
        got = rlab.cell(row=r, column=3).value
        want = exp_lab[tech]
        ok = close(got, want) if isinstance(want, float) else got == want
        if not ok:
            lab_ok = False
            lab_bad.append((tech, got, want))
    check("recalc: Lab examples (except XLOOKUP) match expected", lab_ok,
          str(lab_bad))
    xlookup_val = rlab.cell(row=2, column=3).value
    check("recalc: Lab XLOOKUP is the product name or #NAME? (LibreOffice "
          "before 25.2 has no XLOOKUP)",
          xlookup_val in ("Washing Powder 3kg", "#NAME?"),
          f"got {xlookup_val!r}")
    errors = [(ws.title, c.coordinate, c.value)
              for ws in rw.worksheets for row in ws.iter_rows() for c in row
              if isinstance(c.value, str) and c.value.startswith("#")]
    check("recalc: no error cells except the documented Lab XLOOKUP cell",
          errors == [] or errors == [("Formula Lab", "C2", "#NAME?")],
          str(errors))

print(f"\n{passed} passing, {failed} failing")
sys.exit(1 if failed else 0)
