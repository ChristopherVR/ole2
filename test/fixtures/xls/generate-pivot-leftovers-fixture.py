"""Pivot tables whose filters by value meet errors, or collapsed items without data, in Excel 16.

python generate-pivot-leftovers-fixture.py

Original neutral content. Every table shows a case in which Excel goes on with a number or an item that is
no longer there. Only an Excel started here is used, and it is closed again.
"""
import os

import win32com.client

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "workbook-pivot-leftovers.xls")
ROW, COLUMN = 1, 2
SUM, AVERAGE, DEVIATION = -4157, -4106, -4155
TOP_PERCENT, BOTTOM_PERCENT, TOP_SUM, BOTTOM_SUM, BOTTOM_COUNT, EQUALS, NOT, MORE = 3, 4, 5, 6, 2, 7, 8, 9
NONE = (False,) * 12

# Shop, item, size, number. `None` is an empty cell; the first group has all of its numbers.
ROWS = [
    ("Ash", "Milk", "L", 1), ("Ash", "Milk", "S", 2), ("Ash", "Rice", "L", 5), ("Ash", "Tea", "S", 8),
    ("Birch", "Milk", "L", None), ("Birch", "Rice", "S", 3), ("Birch", "Tea", "L", 4),
    ("Cedar", "Milk", "S", 6), ("Cedar", "Rice", "L", None), ("Cedar", "Rice", "S", None),
    ("Dogwood", "Tea", "L", 7), ("Dogwood", "Tea", "S", 9),
    ("Elm", "Milk", "L", 20), ("Elm", "Rice", "L", None), ("Elm", "Tea", "S", 10),
]
ERRORS = [
    ("Ash", "Milk", "L", 4), ("Elm", "Rice", "S", "#N/A"), ("Ash", "Rice", "L", "#VALUE!"), ("Ash", "Tea", "S", 6),
    ("Birch", "Tea", "L", "#N/A"), ("Birch", "Milk", "S", "#DIV/0!"), ("Birch", "Rice", "L", 3),
    ("Cedar", "Milk", "L", "#NUM!"), ("Cedar", "Rice", "S", 12), ("Cedar", "Tea", "L", 2), ("Elm", "Milk", "L", 5),
]
SHOP, ITEM, SIZE = "Shop", "Item", "Size"
# Data, rows, function, fields that show items without data, collapsed items, filters, whether empty results are blank.
CASES = [
    (ROWS, [SHOP, ITEM], AVERAGE, [ITEM], {}, [(ITEM, BOTTOM_PERCENT, 50)], False),
    (ROWS, [SHOP, ITEM], AVERAGE, [ITEM], {}, [(ITEM, TOP_PERCENT, 80)], False),
    (ROWS, [SHOP, ITEM], AVERAGE, [ITEM], {}, [(ITEM, TOP_SUM, 9)], False),
    (ROWS, [SHOP, ITEM], AVERAGE, [ITEM], {}, [(ITEM, BOTTOM_SUM, 9)], True),
    (ERRORS, [SHOP, ITEM], SUM, [], {}, [(ITEM, BOTTOM_PERCENT, 80)], True),
    (ERRORS, [SHOP, ITEM], AVERAGE, [ITEM], {}, [(ITEM, TOP_PERCENT, 80)], False),
    (ERRORS, [SHOP, ITEM], SUM, [], {}, [(ITEM, TOP_SUM, 5)], True),
    (ROWS, [SHOP, ITEM], DEVIATION, [], {}, [(ITEM, NOT, 0)], True),
    (ROWS, [SHOP, ITEM, SIZE], SUM, [ITEM], {ITEM: ["Rice"]}, [(SIZE, EQUALS, 500)], True),
    (ROWS, [SHOP, ITEM, SIZE], SUM, [ITEM, SIZE], {ITEM: ["Milk", "Rice"]}, [(SIZE, MORE, 4)], True),
    (ROWS, [SHOP, ITEM, SIZE], SUM, [ITEM, SIZE], {SHOP: ["Ash"], ITEM: ["Milk"]}, [(SIZE, BOTTOM_COUNT, 1), (ITEM, MORE, 6)], True),
    (ROWS, [SHOP, ITEM, SIZE], SUM, [SHOP, ITEM, SIZE], {ITEM: ["Milk", "Tea"]}, [(SIZE, EQUALS, 0), (SHOP, BOTTOM_PERCENT, 50)], True),
]

excel = win32com.client.DispatchEx("Excel.Application")
try:
    excel.DisplayAlerts = False
    excel.AutomationSecurity = 3
    book = excel.Workbooks.Add()
    book.CheckCompatibility = False
    data = book.Worksheets(1)
    data.Name = "Data"
    caches = []
    for at, rows in enumerate((ROWS, ERRORS)):
        for y, row in enumerate([(SHOP, ITEM, SIZE, "Units"), *rows]):
            for x, value in enumerate(row):
                cell = data.Cells(y + 1, x + 1 + at * 6)
                if isinstance(value, str) and value.startswith("#"):
                    cell.Formula = "=" + value
                elif value is not None:
                    cell.Value = value
        caches.append((rows, f"Data!R1C{1 + at * 6}:R{len(rows) + 1}C{4 + at * 6}"))
    for i, (rows, placed, function, shown, collapsed, filters, blank) in enumerate(CASES):
        sheet = book.Worksheets.Add(None, book.Worksheets(book.Worksheets.Count))
        sheet.Name = f"t{i}"
        cache = book.PivotCaches().Create(1, next(area for own, area in caches if own is rows), 4)
        table = cache.CreatePivotTable(sheet.Range("B4"), sheet.Name, True, 4)
        for name in placed:
            field = table.PivotFields(name)
            field.Orientation = ROW
            field.ShowAllItems = name in shown
        table.RowAxisLayout(1)
        table.AddDataField(table.PivotFields("Units"), "Result", function)
        table.DisplayNullString = blank
        for name, items in collapsed.items():
            for item in items:
                table.PivotFields(name).PivotItems(item).ShowDetail = False
        for name, kind, limit in filters:
            table.PivotFields(name).PivotFilters.Add2(kind, table.PivotFields("Result"), limit)
    # The name of the person at the computer does not belong in a fixture.
    book.RemovePersonalInformation = True
    if os.path.exists(OUT):
        os.remove(OUT)
    book.SaveAs(OUT, 56)
    book.Close(False)
finally:
    excel.Quit()
