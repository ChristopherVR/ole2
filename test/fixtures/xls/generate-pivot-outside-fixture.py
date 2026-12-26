"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-pivot-outside-fixture.py   (Windows, Excel, pywin32)
Writes pivot tables on a range and a name of another workbook and on a database query, that other
workbook after it changed, and what the tables show in Excel once they are refreshed.
"""
import json
import os
import shutil
import datetime
import win32com.client

OUT = os.path.dirname(os.path.abspath(__file__))
FOLDER = r"C:\Users\Public\ole2-fixture"
SOURCE = os.path.join(FOLDER, "workbook-pivot-source.xls")
DRIVER = "Driver={Microsoft Excel Driver (*.xls, *.xlsx, *.xlsm, *.xlsb)};DriverId=790;"


def rows(factor):
    start = datetime.datetime(2020, 1, 1)
    yield ("Kind", "Day", "Units", "Cost")
    for i in range(12):
        day = start + datetime.timedelta(days=i * 17)
        yield ("abca"[i % 4], day, i * factor + 1, None if i == 4 else i * 1.5)


def fill(sheet, factor):
    sheet.Range("A1:D13").Value = [tuple(value if not isinstance(value, datetime.datetime) else (value - datetime.datetime(1899, 12, 30)).days for value in row) for row in rows(factor)]
    sheet.Range("B2:B13").NumberFormat = "m/d/yyyy"


def query(cache):
    cache.Connection = f"ODBC;DBQ={SOURCE};{DRIVER}"
    cache.CommandType = 2
    cache.CommandText = "SELECT * FROM `Data set$` WHERE Units > 0 AND " + " AND ".join(f"Units <> {-i}" for i in range(1, 14))
    return cache


def show(book):
    out = {}
    for sheet in book.Worksheets:
        for table in sheet.PivotTables():
            area = table.TableRange1
            out[table.Name] = {"address": area.Address, "text": [[area.Cells(r, c).Text for c in range(1, area.Columns.Count + 1)] for r in range(1, area.Rows.Count + 1)]}
    return out


def main():
    app = win32com.client.DispatchEx("Excel.Application")
    os.makedirs(FOLDER, exist_ok=True)
    try:
        app.DisplayAlerts = False
        app.AutomationSecurity = 3
        source = app.Workbooks.Add()
        source.CheckCompatibility = False
        source.Author = "ole2"
        sheet = source.Worksheets(1)
        sheet.Name = "Data set"
        fill(sheet, 1)
        source.Names.Add("Rows", "='Data set'!$A$1:$D$13")
        source.SaveAs(SOURCE, 56)
        source.Close(False)
        book = app.Workbooks.Add()
        book.CheckCompatibility = False
        book.Author = "ole2"
        makers = {
            "Range": lambda: book.PivotCaches().Create(1, f"'{FOLDER}\\[workbook-pivot-source.xls]Data set'!R1C1:R13C4", 1),
            "Name": lambda: book.PivotCaches().Create(1, f"'{SOURCE}'!Rows", 1),
            "Query": lambda: query(book.PivotCaches().Add(2)),
        }
        for name, make in makers.items():
            place = book.Worksheets.Add(None, book.Worksheets(book.Worksheets.Count))
            place.Name = name
            table = make().CreatePivotTable(place.Range("B4"), "P" + name, True, 1)
            table.PivotFields("Kind").Orientation = 1
            if name != "Query":
                table.PivotFields("Day").Orientation = 2
                place.Range("C5").Group(True, True, 1, (False, False, False, False, True, False, False))
            table.AddDataField(table.PivotFields("Units"), "Sum of units", -4157)
            table.AddDataField(table.PivotFields("Cost"), "Mean", -4106)
        path = os.path.join(FOLDER, "workbook-pivot-outside.xls")
        before = show(book)
        book.SaveAs(path, 56)
        book.Close(False)
        source = app.Workbooks.Open(SOURCE, 0)
        fill(source.Worksheets(1), 3)
        source.Save()
        source.Close(False)
        shutil.copy(path, os.path.join(OUT, "workbook-pivot-outside.xls"))
        shutil.copy(SOURCE, os.path.join(OUT, "workbook-pivot-source.xls"))
        book = app.Workbooks.Open(path, 0)
        for cache in book.PivotCaches():
            cache.Refresh()
        with open(os.path.join(OUT, "workbook-pivot-outside.json"), "w", encoding="utf-8", newline="\n") as file:
            json.dump({"before": before, "after": show(book)}, file, indent=1)
            file.write("\n")
    finally:
        for item in list(app.Workbooks):
            item.Close(False)
        app.Quit()
        shutil.rmtree(FOLDER, ignore_errors=True)


main()
