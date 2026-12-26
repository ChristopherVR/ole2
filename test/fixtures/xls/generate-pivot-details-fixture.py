"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-pivot-details-fixture.py [seed]   (Windows, Excel, pywin32)
Writes small pivot tables, of Excel 2000 to 2003 and of 2007 and later, that join settings which bear on
each other: items without data, collapsed items, totals of several functions at every level, merged labels,
empty results as zeros and filters by value. The seed is fixed; every table was refreshed by Excel.
"""
import os
import random
import sys
import win32com.client

OUT = os.path.dirname(os.path.abspath(__file__))
R = random.Random(int(sys.argv[1]) if len(sys.argv) > 1 else 5)
FIELDS = ["Region", "Item", "Size", "Day"]
ROWS = [("Region", "Item", "Size", "Day", "Units", "Price")]
for i in range(26):
    ROWS.append((R.choice(["North", "South", "East"]), R.choice(["Tea", "Milk", "Rice"]), R.choice(["L", "M", 5]),
                 43831 + R.randrange(2) * 23, 3 + (i * 7) % 41, None if i % 9 == 4 else 1.5 * (i % 5) + 1))
NONE = (False,) * 12


def attempt(action):
    """Excel refuses some combinations; the table then stays as it is."""
    try:
        action()
    except Exception:
        pass


def settle(pivot, newer):
    chance = lambda share: R.random() < share
    put = lambda target, name, value: attempt(lambda: setattr(target, name, value))
    chosen = R.sample(FIELDS, R.choice([2, 3, 3]))
    across = R.choice([0, 0, 1, len(chosen)])
    rows, columns = chosen[across:], chosen[:across]
    field = {name: pivot.PivotFields(name) for name in FIELDS + ["Units", "Price"]}.get
    for orientation, names in ((1, rows), (2, columns)):
        for name in names:
            field(name).Orientation = orientation
    values = R.choice([1, 1, 2])
    for at, name in enumerate(R.sample(["Units", "Price"], values)):
        pivot.AddDataField(field(name), f"V{at}", R.choice([-4157, -4106, -4112]))
    if values > 1 and chance(.5):
        attempt(lambda: setattr(pivot.DataPivotField, "Orientation", 1))
    if newer and chance(.6):
        pivot.RowAxisLayout(R.choice([0, 1, 2]))
    else:
        for name in rows:
            put(field(name), "LayoutForm", R.choice([0, 1]))
    for name in chosen:
        if chance(.35):
            put(field(name), "Subtotals", NONE)
        elif chance(.6):
            picked = R.sample(range(1, 12), 2)
            put(field(name), "Subtotals", tuple(i in picked for i in range(12)))
        if chance(.4):
            put(field(name), "ShowAllItems", True)
        if chance(.1):
            put(field(name), "LayoutBlankLine", True)
        if chance(.3):
            attempt(lambda: field(name).AutoSort(R.choice([1, 2]), "V0"))
    pivot.ManualUpdate = False
    if chance(.5):
        attempt(lambda: setattr(field(R.choice(chosen)).PivotItems(2), "ShowDetail", False))
    put(pivot, "MergeLabels", chance(.3))
    put(pivot, "DisplayNullString", not chance(.4))
    if newer and chance(.2):
        attempt(lambda: field(chosen[-1]).PivotFilters.Add2(R.choice([1, 2]), pivot.DataFields(1), 1))
    pivot.RefreshTable()


excel = win32com.client.DispatchEx("Excel.Application")
try:
    excel.DisplayAlerts = False
    book = excel.Workbooks.Add()
    book.CheckCompatibility = False
    excel.ScreenUpdating = False
    data = book.Worksheets(1)
    data.Name = "Data"
    data.Range(f"A1:F{len(ROWS)}").Value = ROWS
    data.Range(f"D2:D{len(ROWS)}").NumberFormat = "m/d/yyyy"
    caches = {version: book.PivotCaches().Create(1, f"Data!R1C1:R{len(ROWS)}C6", version) for version in (0, 4)}
    for index in range(36):
        version = 4 if index % 3 else 0
        sheet = book.Worksheets.Add(None, book.Worksheets(book.Worksheets.Count))
        sheet.Name = f"{'newer' if version else 'classic'}{index}"
        pivot = caches[version].CreatePivotTable(sheet.Range("B8"), sheet.Name, True, version)
        pivot.ManualUpdate = True
        settle(pivot, version > 0)
    book.RemovePersonalInformation = True
    path = os.path.join(OUT, "workbook-pivot-details.xls")
    if os.path.exists(path):
        os.remove(path)
    book.SaveAs(path, 56)
    book.Close(False)
finally:
    excel.Quit()
