"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-payments-fixture.py   (Windows, Excel, pywin32)
Asks a new Excel for payments at a constant rate, with random and with extreme arguments. No workbook is saved.
"""
import json
import os
import random
import win32com.client

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "workbook-payments.json")
ERRORS = {-2146826252: "#NUM!", -2146826281: "#DIV/0!"}


def formulas():
    random.seed(20270102)
    pick, uniform, whole = random.choice, random.uniform, random.randint
    for i in range(150):
        odd = i >= 110
        rate = pick([0, -1, -1.5, 1e-9, 0.375, -0.375, 3, 100, -0.99999]) if odd else pick([round(uniform(0.0005, 0.02), 6), round(uniform(0.01, 0.9), 3), -round(uniform(0.001, 0.6), 3)])
        n = pick([0, 1, -1, 2.5, 60.25, 360, 1000]) if odd else pick([whole(1, 12), whole(12, 60), whole(60, 360)])
        money = lambda: pick([0, round(uniform(-90000, 90000), 2), whole(1, 900) * 1000])
        pv, fv, start = money(), money(), i % 2
        period = pick([1, 1.5, n, 0, n + 0.5]) if odd else whole(1, n)
        yield f"PMT({rate},{n},{pv},{fv},{start})"
        yield f"IPMT({rate},{period},{n},{pv},{fv},{start})"
        yield f"PPMT({rate},{period},{n},{pv},{fv},{start})"
        yield f"NPER({rate},{-round(uniform(1000, 9000), 2)},{round(uniform(100, 90000), 2)},{fv},{start})"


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
