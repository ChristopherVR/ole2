"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-seasons-fixture.py   (Windows, Excel, pywin32)
Asks a new Excel for the season it finds in random series, and for a forecast with it. No workbook is saved.
"""
import json
import math
import os
import random
import win32com.client

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "workbook-seasons.json")


def series():
    random.seed(20270101)
    pick, gauss = random.choice, random.gauss
    for i in range(170):
        n = random.randint(301, 420) if i >= 164 else random.randint(8, 60)
        period, second = random.randint(2, max(2, int(n * 0.45))), random.randint(2, max(2, int(n * 0.4)))
        size, noise, slope, shape = pick([5, 10, 20, 40]), pick([1, 3, 6, 10]), pick([0, 0, 1, -1]) * 90 / n, [gauss(0, 1) for _ in range(period)]
        kind, walk, values = i % 5, 0.0, []
        for k in range(n):
            wave = math.sin(2 * math.pi * k / period)
            walk += gauss(0, size / 3)
            part = (wave, shape[k % period], 2 * (k % period == 0), wave + 0.7 * math.sin(2 * math.pi * k / second + 1), walk / size)[kind]
            values.append(round(100 + slope * k + gauss(0, noise) + size * part, 1))
        yield values


def main():
    app = win32com.client.DispatchEx("Excel.Application")
    try:
        app.DisplayAlerts = False
        book = app.Workbooks.Add()
        sheet = book.Worksheets(1)
        sheet.Range("A1:A420").Value2 = [(k + 1,) for k in range(420)]
        rows = []
        for values in series():
            n = len(values)
            sheet.Range("B1:B420").ClearContents()
            sheet.Range(f"B1:B{n}").Value2 = [(value,) for value in values]
            sheet.Range("D1").Formula = f"=FORECAST.ETS.SEASONALITY(B1:B{n},A1:A{n})"
            sheet.Range("D2").Formula = f"=FORECAST.ETS({n + 2},B1:B{n},A1:A{n})"
            rows.append([int(sheet.Range("D1").Value2), sheet.Range("D2").Value2, values])
        book.Close(False)
        build = f"Microsoft Excel {app.Version}.{app.Build}"
    finally:
        app.Quit()
    with open(OUT, "w", encoding="utf-8", newline="\n") as file:
        file.write('{\n"producer": ' + json.dumps(build) + ',\n"series": [\n')
        file.write(",\n".join(json.dumps(row) for row in rows))
        file.write("\n]\n}\n")


if __name__ == "__main__":
    main()
