"""Pivot tables with items without data, filters and collapsed items, in Excel 16.

python generate-pivot-empty-items-fixture.py [seed]

Every table is refreshed after its filters are set, so its cells are what Excel lays out by itself.
Settings are drawn from a fixed seed. Only an Excel started here is used, and it is closed again.
"""
import os
import random
import sys

import win32com.client

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "workbook-pivot-empty-items.xls")
SEED = int(sys.argv[1]) if len(sys.argv) > 1 else 601
COUNT = 36
ROW, COLUMN = 1, 2
NONE = (False,) * 12
FIELDS = ["Region", "Item", "Size", "Day"]
SUM, AVERAGE, COUNT_OF = -4157, -4106, -4112

random_ = random.Random(SEED)
pick = random_.choice


def chance(share):
    return random_.random() < share


def source():
    rows = [("Region", "Item", "Size", "Day", "Units", "Price")]
    for i in range(16):
        rows.append((pick(["North", "South", "East"]), pick(["Tea", "Milk", "Rice"]), pick(["L", "M", 5]),
                     43831 + pick([0, 23]), 3 + (i * 7) % 41, None if i % 9 == 4 else 1.5 * (i % 5) + 1))
    return rows


def add_filter(table, name, values):
    filters = table.PivotFields(name).PivotFilters
    kind = random_.random()
    if name == "Day" and kind < .4:
        filters.Add2(pick([33, 34]), None, "2020-01-01")
    elif kind < .35:
        filters.Add2(random_.randrange(15, 27), None, pick(["M", "S", "a", "T*", "?a", "Rice", "5", "North"]))
    else:
        number = random_.randrange(1, 13)
        limit = pick([1, 2]) if number < 3 else pick([20, 50, 90]) if number < 5 else pick([0, 10, 25, 60, 100])
        filters.Add2(number, table.PivotFields(f"V{random_.randrange(values)}"), limit)


def settle(table):
    chosen = random_.sample(FIELDS, pick([2, 3, 3]))
    across = pick([0, 0, 1, len(chosen)])
    fields = {name: table.PivotFields(name) for name in [*FIELDS, "Units", "Price"]}
    for name in chosen[across:]:
        fields[name].Orientation = ROW
    for name in chosen[:across]:
        fields[name].Orientation = COLUMN
    values = pick([1, 1, 2])
    for at, name in enumerate(random_.sample(["Units", "Price"], values)):
        table.AddDataField(fields[name], f"V{at}", pick([SUM, SUM, AVERAGE, COUNT_OF]))
    if values > 1 and chance(.5):
        table.DataPivotField.Orientation = ROW
    table.RowAxisLayout(pick([0, 1, 2]))
    shown = {name for name in chosen if chance(.55)} or {pick(chosen)}
    for name in chosen:
        if chance(.3):
            fields[name].Subtotals = NONE
        elif chance(.3):
            functions = random_.sample(range(1, 12), 2)
            fields[name].Subtotals = tuple(i in functions for i in range(12))
        if name in shown:
            fields[name].ShowAllItems = True
        if chance(.1):
            fields[name].LayoutBlankLine = True
        if chance(.25):
            fields[name].AutoSort(pick([1, 2]), "V0")
    table.ManualUpdate = False
    if chance(.2):
        fields[pick(chosen)].PivotItems(2).ShowDetail = False
    table.MergeLabels = chance(.2)
    table.DisplayNullString = not chance(.3)
    for name in random_.sample(chosen, pick([1, 1, 2])):
        add_filter(table, name, values)
    table.RefreshTable()


excel = win32com.client.DispatchEx("Excel.Application")
try:
    excel.DisplayAlerts = False
    excel.AutomationSecurity = 3
    excel.ScreenUpdating = False
    book = excel.Workbooks.Add()
    book.CheckCompatibility = False
    data = book.Worksheets(1)
    data.Name = "Data"
    rows = source()
    data.Range(f"A1:F{len(rows)}").Value = rows
    data.Range(f"D2:D{len(rows)}").NumberFormat = "m/d/yyyy"
    cache = book.PivotCaches().Create(1, f"Data!R1C1:R{len(rows)}C6", 4)
    for i in range(COUNT):
        sheet = book.Worksheets.Add(None, book.Worksheets(book.Worksheets.Count))
        sheet.Name = f"t{i}"
        table = cache.CreatePivotTable(sheet.Range("B8"), sheet.Name, True, 4)
        table.ManualUpdate = True
        settle(table)
    # The name of the person at the computer does not belong in a fixture.
    book.RemovePersonalInformation = True
    if os.path.exists(OUT):
        os.remove(OUT)
    book.SaveAs(OUT, 56)
    book.Close(False)
finally:
    excel.Quit()
