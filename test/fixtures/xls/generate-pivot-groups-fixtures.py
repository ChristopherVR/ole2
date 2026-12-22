"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-pivot-groups-fixtures.py   (Windows, Excel, pywin32)
Writes pivot tables with groups, calculated fields and items, and outline layout.
"""
import os
import win32com.client

OUT = os.path.dirname(os.path.abspath(__file__))
app = win32com.client.DispatchEx("Excel.Application")
try:
    app.DisplayAlerts = False
    app.AutomationSecurity = 3

    book = app.Workbooks.Add()
    book.CheckCompatibility = False
    data = book.Worksheets(1)
    data.Name = "Data"
    rows = [("Day", "Item", "Qty", "Cost")]
    for i in range(24):
        rows.append((43831 + i * 23, ("Pen", "Ink", "Cap", "Pad")[i % 4], 3 + (i * 7) % 41, 1.5 * (i % 5) + 1))
    data.Range("A1:D25").Value = rows
    data.Range("A2:A25").NumberFormat = "m/d/yyyy"

    def table(name, fields, values=("Qty",)):
        sheet = book.Worksheets.Add(None, book.Worksheets(book.Worksheets.Count))
        sheet.Name = name
        cache = book.PivotCaches().Create(1, "Data!R1C1:R25C4", 1)
        pivot = cache.CreatePivotTable(sheet.Range("A4"), "P" + name, True, 1)
        for field in fields:
            pivot.PivotFields(field).Orientation = 1
        for value in values:
            pivot.AddDataField(pivot.PivotFields(value))
        return sheet, pivot

    sheet, pivot = table("Dates", ["Day"])
    sheet.Range("A6").Group(True, True, 1, (False, False, False, False, True, True, True))
    sheet, pivot = table("Nums", ["Qty"], ("Cost",))
    sheet.Range("A6").Group(0, 40, 10)
    sheet, pivot = table("Text", ["Item"])
    sheet.Range("A6:A7").Group()
    sheet, pivot = table("Calc", ["Item"])
    pivot.CalculatedFields().Add("Margin", "=Qty*2-Cost")
    pivot.AddDataField(pivot.PivotFields("Margin"))
    sheet, pivot = table("CItem", ["Item"])
    pivot.PivotFields("Item").CalculatedItems().Add("Both", "=Pen+Ink*2")
    sheet, pivot = table("Outl", ["Item", "Cost"])
    pivot.PivotFields("Item").LayoutForm = 0
    pivot.PivotFields("Item").LayoutBlankLine = True
    book.SaveAs(os.path.join(OUT, "workbook-pivot-groups.xls"), 56)
    book.Close(False)

    book = app.Workbooks.Add()
    book.CheckCompatibility = False
    data = book.Worksheets(1)
    data.Name = "Data"
    rows = [("Area", "Item", "Size", "Qty")]
    for i in range(16):
        rows.append((("N", "S")[i % 2], ("Pen", "Ink", "Cap")[i % 3], ("L", "M")[(i // 3) % 2], 3 + (i * 7) % 41))
    data.Range("A1:D17").Value = rows
    cache = book.PivotCaches().Create(1, "Data!R1C1:R17C4", 1)
    sheet = book.Worksheets.Add(None, data)
    sheet.Name = "P"

    def outline(name, col, fields, columns, top, blank, count=False):
        pivot = cache.CreatePivotTable(sheet.Cells(4, col), name, True, 1)
        for field in fields:
            pivot.PivotFields(field).Orientation = 1
        for field in columns:
            pivot.PivotFields(field).Orientation = 2
        pivot.AddDataField(pivot.PivotFields("Qty"))
        if count:
            pivot.AddDataField(pivot.PivotFields("Qty"), "N of", -4112)
        for field in ("Area", "Item"):
            pivot.PivotFields(field).LayoutForm = 1
            pivot.PivotFields(field).LayoutSubtotalLocation = 1 if top else 2
            pivot.PivotFields(field).LayoutBlankLine = blank

    outline("Top", 1, ["Area", "Item", "Size"], [], True, False)
    outline("Bottom", 7, ["Area", "Item"], ["Size"], False, True)
    outline("Two", 14, ["Area", "Item"], [], True, True, True)
    book.SaveAs(os.path.join(OUT, "workbook-pivot-outline.xls"), 56)
    book.Close(False)
finally:
    app.Quit()
