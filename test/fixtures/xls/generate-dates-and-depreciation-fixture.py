"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-dates-and-depreciation-fixture.py   (Windows, Excel, pywin32)
Asks a new Excel for coupon days, days between dates, depreciation, MROUND and distributions at the edge of their
arguments. No workbook is saved.
"""
import json
import os
import random
import win32com.client

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "workbook-dates-and-depreciation.json")
ERRORS = {-2146826252: "#NUM!", -2146826281: "#DIV/0!"}


def date(first, last):
    return f"DATE({random.randint(first, last)},{random.choice([2, random.randint(1, 12)])},{random.choice([28, 29, 30, 31, random.randint(1, 28)])})"


def formulas():
    random.seed(20270103)
    pick, uniform, whole = random.choice, random.uniform, random.randint
    for i in range(120):
        start, end, frequency = date(1999, 2012), date(2013, 2022), pick([1, 2, 4])
        yield f"COUPDAYS({start},{end},{frequency},1)"
        yield f"COUPDAYSNC({start},{end},{frequency},0)"
        yield f'DATEDIF({start},{end},"yd")'
        cost, spent, salvage = whole(1000, 99999), pick([0, whole(1, 365), whole(366, 900)]), pick([0, whole(1, 500)])
        yield f"AMORLINC({cost},{start},{start}+{spent},{salvage},{whole(0, 6)},{pick([0.1, 0.2, 0.344])},{pick([0, 1, 1, 3, 4])})"
        yield f"AMORDEGRC({cost},{start},{start}+{spent},{salvage},{whole(0, 5)},{pick([0.1, 0.15, 0.2, 0.25, 0.3, 0.4, '1/3', '1/6'])},{pick([0, 1, 1, 3, 4])})"
        life = whole(1, 12)
        first = round(uniform(0, life), 2)
        yield f"VDB({cost},{pick([0, cost // 9, cost + 200])},{life},{first},{round(uniform(first, life), 2)},{pick([0.5, 1, 1.5, 2, 2.8])})"
        step = pick([0.05, 0.1, 0.2, 1.1, 4.9, round(uniform(0.1, 9), 1)])
        yield f"MROUND({float('%.12g' % (step * (whole(0, 60) + 0.5)))},{step})"
        yield f"TINV({round(uniform(1, 2), 3)},{whole(1, 40)})"
    yield from ["VDB(7703,0,1,1,1,1,FALSE)", "TINV(1.1,28.7)", "TINV(1.5,1)", "POISSON(0,-1,TRUE)", "NEGBINOMDIST(1,1,0)", "HYPGEOMDIST(0,0,0,0)", "TDIST(1E-9,5,2)", "TDIST(1E-9,5,1)"]


def main():
    app = win32com.client.DispatchEx("Excel.Application")
    try:
        app.DisplayAlerts = False
        book = app.Workbooks.Add()
        asked = list(formulas())
        target = book.Worksheets(1).Range(f"A1:A{len(asked)}")
        target.Formula = [("=" + text,) for text in asked]
        values = [row[0] for row in target.Value2]
        book.Close(False)
    finally:
        app.Quit()
    rows = [[text, ERRORS[value] if isinstance(value, int) else value] for text, value in zip(asked, values)]
    with open(OUT, "w", encoding="utf-8", newline="\n") as file:
        file.write("[\n" + ",\n".join(json.dumps(row) for row in rows) + "\n]\n")


if __name__ == "__main__":
    main()
