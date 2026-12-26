"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-pivot-rules-fixture.py [seed]   (Windows, Excel, pywin32)
Writes pivot tables of Excel 2007 and later with fields sorted by one row or column (sheets S0 to S11) and
with conditional formats that belong to the table (F0 to F11). Behind them stand pairs of sheets, `<name>`
and `<name> after`: the second is a copy of the first in which Excel made the change that the test names.
"""
import os
import random
import sys
import win32com.client

OUT = os.path.dirname(os.path.abspath(__file__))
R = random.Random(int(sys.argv[1]) if len(sys.argv) > 1 else 8)
FIELDS = ["Region", "Item", "Size"]
ROWS = [("Region", "Item", "Size", "Units", "Price")]
for i in range(26):
    ROWS.append((R.choice(["North", "South", "East"]), R.choice(["Tea", "Milk", "Rice"]), R.choice(["L", "M", 5]),
                 3 + (i * 7) % 41, None if i % 9 == 4 else 1.5 * (i % 5) + 1))
NONE = (False,) * 12


def attempt(action):
    """Excel refuses some combinations; the table then stays as it is."""
    try:
        action()
    except Exception:
        pass


def build(pivot, rows, columns, values):
    for orientation, names in ((1, rows), (2, columns)):
        for name in names:
            pivot.PivotFields(name).Orientation = orientation
    for at, name in enumerate(["Units", "Price"][:values]):
        pivot.AddDataField(pivot.PivotFields(name), f"V{at}", R.choice([-4157, -4106]))
    if values > 1 and R.random() < .5:
        pivot.DataPivotField.Orientation = 1
    if R.random() < .5:
        pivot.RowAxisLayout(R.choice([1, 2]))
    for name in rows + columns:
        if R.random() < .3:
            picked = R.sample(range(1, 12), 2)
            pivot.PivotFields(name).Subtotals = R.choice([NONE, tuple(i in picked for i in range(12))])
    pivot.ManualUpdate = False


def add_format(sheet, cell, scope):
    kind = R.choice([lambda f: f.AddColorScale(3), lambda f: f.Add(1, 5, 20), lambda f: f.AddDatabar(), lambda f: f.AddTop10()])
    attempt(lambda: kind(cell.FormatConditions))
    formats = sheet.Cells.FormatConditions
    attempt(lambda: setattr(formats(formats.Count), "ScopeType", scope))


excel = win32com.client.DispatchEx("Excel.Application")
excel.DisplayAlerts = False
try:
    book = excel.Workbooks.Add()
    while book.Worksheets.Count > 1:
        book.Worksheets(2).Delete()
    data = book.Worksheets(1)
    data.Name = "Data"
    data.Range("A1:E27").Value = ROWS
    cache = book.PivotCaches().Create(1, "Data!R1C1:R27C5", 3)

    def table(name, rows, columns, values=1):
        sheet = book.Worksheets.Add(None, book.Worksheets(book.Worksheets.Count))
        sheet.Name = name
        pivot = cache.CreatePivotTable(sheet.Range("B4"), "P " + name, True, 3)
        pivot.ManualUpdate = True
        build(pivot, rows, columns, values)
        return sheet, pivot

    for i in range(12):
        chosen = R.sample(FIELDS, 3)
        at = R.choice([1, 2])
        rows, columns = chosen[:at], chosen[at:]
        _, pivot = table(f"S{i}", rows, columns, R.choice([1, 1, 2]))
        own, other = R.choice([(rows, "PivotColumnAxis"), (columns, "PivotRowAxis")])
        line = getattr(pivot, other).PivotLines
        attempt(lambda: pivot.PivotFields(R.choice(own)).AutoSort(R.choice([1, 2]), "V0", line(R.randint(1, line.Count)), 1))
        pivot.RefreshTable()
    for i in range(12):
        chosen = R.sample(FIELDS, R.choice([2, 3]))
        at = R.randint(0, len(chosen))
        sheet, pivot = table(f"F{i}", chosen[:at], chosen[at:], R.choice([1, 1, 2]))
        body = pivot.DataBodyRange
        for _ in range(R.choice([1, 2])):
            add_format(sheet, body.Cells(R.randint(1, body.Rows.Count), R.randint(1, body.Columns.Count)), R.choice([0, 1, 1, 2]))
        pivot.RefreshTable()

    def pair(name, prepare, change):
        sheet, pivot = table(name, ["Item"], ["Region"])
        prepare(sheet, pivot)
        sheet.Copy(None, sheet)
        after = book.Worksheets(book.Worksheets.Count)
        after.Name = name + " after"
        change(after.PivotTables(1))

    def orientation(field, value):
        return lambda pivot: setattr(pivot.PivotFields(field), "Orientation", value)

    def sort(_, pivot):
        pivot.PivotFields("Item").AutoSort(2, "V0", pivot.PivotColumnAxis.PivotLines(2), 1)

    def scoped(scope):
        return lambda sheet, pivot: (pivot.RowAxisLayout(1), sheet.Range("D7").FormatConditions.AddColorScale(3), setattr(sheet.Cells.FormatConditions(1), "ScopeType", scope))

    pair("sort", sort, orientation("Region", 0))
    pair("sort kept", sort, orientation("Size", 1))
    for scope, name in enumerate(["cell", "all", "level"]):
        pair(name + " more", scoped(scope), orientation("Size", 1))
        pair(name + " less", scoped(scope), orientation("Region", 0))
    book.RemovePersonalInformation = True
    book.CheckCompatibility = False
    book.SaveAs(os.path.join(OUT, "workbook-pivot-rules.xls"), 56)
    book.Close(False)
finally:
    excel.Quit()
