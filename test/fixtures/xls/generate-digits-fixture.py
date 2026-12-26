"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-digits-fixture.py   (Windows, Excel, pywin32)
Asks Excel for functions whose last digits show the steps of the calculation, with random
arguments. No workbook is saved.
"""
import json
import os
import random
import win32com.client

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "workbook-digits.json")


def array(values):
    return "{" + ",".join(map(repr, values)) + "}"


def formulas():
    random.seed(20261227)
    pick, uniform, whole = random.choice, random.uniform, random.randint
    money = lambda: round(uniform(10, 90000), 2)
    for _ in range(40):
        yield f"POWER({round(uniform(0.01, 30), 3)},{pick([whole(-30, 60), round(uniform(-9, 9), 2)])})"
        rate, n, start = round(uniform(0.001, 0.15), 4), whole(2, 120), whole(0, 1)
        yield f"FV({rate},{n},{-money()},{money()},{start})"
        yield f"PV({rate},{n},{-money()},{money()},{start})"
        yield f"NPER({rate},0,{-money()},{money()})"
        loan, k = f"{n},{money()},{pick([0, money()])},{start}", whole(1, n)
        yield f"PMT({rate},{loan})"
        yield f"IPMT({rate},{k},{loan})"
        yield f"PPMT({rate},{k},{loan})"
        near = pick([0, 0, 1000, 100000])
        values = array([round(near + uniform(-100, 300), whole(0, 4)) for _ in range(whole(2, 20))])
        for name in ("VAR", "VARP", "STDEV", "STDEVP", "DEVSQ"):
            yield f"{name}({values})"
        yield f"PERCENTILE({values},{round(uniform(0.01, 0.99), 3)})"
        life = whole(8, 15)
        for name in ("DB", "DDB"):
            yield f"{name}({money()},{whole(1, 9)},{life},{whole(1, life)})"
        size = whole(3, 12)
        x, y = ([round(uniform(-100, 300), 1) for _ in range(size)] for _ in range(2))
        yield f"FORECAST({round(uniform(-50, 50), 2)},{array(y)},{array(x)})"
        yield f"NORMDIST({round(uniform(-50, 50), 2)},{round(uniform(-50, 50), 2)},{round(uniform(5, 30), 2)},FALSE)"


def main():
    excel = win32com.client.DispatchEx("Excel.Application")
    try:
        excel.DisplayAlerts = False
        sheet = excel.Workbooks.Add().Worksheets(1)
        results = []
        for formula in formulas():
            sheet.Range("A1").Formula = "=" + formula
            results.append([formula, sheet.Range("A1").Value2])
    finally:
        excel.Quit()
    with open(OUT, "w", newline="\n") as out:
        out.write("[\n" + ",\n".join(json.dumps(row) for row in results) + "\n]\n")


main()
