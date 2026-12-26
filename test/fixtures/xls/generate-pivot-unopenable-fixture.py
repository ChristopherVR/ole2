"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-pivot-unopenable-fixture.py   (Windows, Excel, pywin32)
Excel 16 cannot open a .xls file again that it saved after refreshing a pivot table with date
groups. This makes such a file, and stops when Excel can open it after all.
"""
import os
import shutil
import tempfile
import win32com.client

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "workbook-pivot-unopenable.xls")


def main():
    folder = tempfile.mkdtemp()
    path = os.path.join(folder, "table.xls")
    app = win32com.client.DispatchEx("Excel.Application")
    try:
        app.DisplayAlerts = False
        app.AutomationSecurity = 3
        book = app.Workbooks.Add()
        book.CheckCompatibility = False
        book.Author = "ole2"
        data = book.Worksheets(1)
        data.Name = "Data"
        data.Range("A1:B7").Value2 = [("Day", "Units")] + [(43831 + 40 * i, i + 1) for i in range(6)]
        data.Range("A2:A7").NumberFormat = "m/d/yyyy"
        sheet = book.Worksheets.Add(None, data)
        sheet.Name = "Table"
        table = book.PivotCaches().Create(1, data.Range("A1:B7"), 1).CreatePivotTable(sheet.Range("A3"), "Table", True, 1)
        table.PivotFields("Day").Orientation = 1
        table.AddDataField(table.PivotFields("Units"), "Sum of units", -4157)
        sheet.Range("A4").Group(True, True, 1, (False, False, False, False, True, False, False))
        table.RefreshTable()
        book.SaveAs(path, 56)
        book.Close(False)
        try:
            app.Workbooks.Open(path, 0)
        except Exception:
            shutil.copy(path, OUT)
        else:
            raise SystemExit("Excel opens the file: nothing to record")
    finally:
        for item in list(app.Workbooks):
            item.Close(False)
        app.Quit()
        shutil.rmtree(folder, ignore_errors=True)


main()
