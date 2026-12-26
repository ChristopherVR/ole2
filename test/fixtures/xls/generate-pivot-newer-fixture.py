"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-pivot-newer-fixture.py [seed]   (Windows, Excel, pywin32)
Writes pivot tables of Excel 2007 and later with settings chosen at random from a fixed seed:
layouts, subtotals, sorting, filters, captions and calculated items. Every table was refreshed by Excel.
"""
import os
import random
import sys
import win32com.client

OUT = os.path.dirname(os.path.abspath(__file__))
R = random.Random(int(sys.argv[1]) if len(sys.argv) > 1 else 7)
KINDS = ["plain"] * 12 + ["filter"] * 12 + ["calc"] * 6
FIELDS = ["Region", "Item", "Size", "Day"]
ROWS = [("Region", "Item", "Size", "Day", "Units", "Price")]
for i in range(24):
    ROWS.append((R.choice(["North", "South", "East", "West"]), R.choice(["Tea", "Milk", "Rice", "Salt"]), R.choice(["L", "M", "S", 5]),
                 43831 + R.randrange(9) * 23, 3 + (i * 7) % 41, None if i % 9 == 4 else 1.5 * (i % 5) + 1))
NONE = (False,) * 12


def attempt(action):
    """Excel refuses some combinations; the table then stays as it is."""
    try:
        action()
    except Exception:
        pass


def settle(pivot, kind):
    chance = lambda share: R.random() < share
    put = lambda target, name, value: attempt(lambda: setattr(target, name, value))
    count = R.choice([1, 1, 2, 2, 3])
    across = R.choice([0, 0, 1, 1])
    paged = R.choice([0, 0, 1]) if kind != "calc" and count + across < 4 else 0
    chosen = R.sample(FIELDS, count + across + paged)
    rows, columns, pages = chosen[:count], chosen[count:count + across], chosen[count + across:]
    # A field answers to its caption once it has one.
    known = {name: pivot.PivotFields(name) for name in FIELDS + ["Units", "Price"]}
    field = known.get
    for orientation, names in ((1, rows), (2, columns), (3, pages)):
        for name in names:
            field(name).Orientation = orientation
    values = R.choice([1, 1, 2])
    for at, name in enumerate(R.sample(["Units", "Price"], values)):
        pivot.AddDataField(field(name), f"V{at} {name}", R.choice([-4157, -4112, -4136, -4139]))
        if chance(.3):
            pivot.DataFields(at + 1).NumberFormat = R.choice(["0.00", "#,##0", "0%"])
    if values > 1 and chance(.5):
        attempt(lambda: setattr(pivot.DataPivotField, "Orientation", 1))
    layout = R.choice([0, 0, 1, 2, None])
    if layout is not None:
        pivot.RowAxisLayout(layout)
    for name in rows + columns:
        item = field(name)
        if layout is None:
            put(item, "LayoutForm", R.choice([0, 1]))
            put(item, "LayoutCompactRow", chance(.5))
        if chance(.2):
            put(item, "LayoutSubtotalLocation", R.choice([1, 2]))
        if chance(.12):
            put(item, "LayoutBlankLine", True)
        if chance(.2):
            put(item, "Subtotals", NONE)
        elif kind == "plain" and chance(.2):
            own = R.choice([(1, 2), (3,), (1,)])
            put(item, "Subtotals", tuple(i in own for i in range(12)))
        if chance(.2):
            attempt(lambda: item.AutoSort(R.choice([1, 2]), R.choice([name, pivot.DataFields(1).Name])))
        if chance(.15):
            put(item, "Caption", name + " cap")
    if kind == "calc":
        for name in [name for name in rows + columns if name in ("Item", "Region")][:1]:
            attempt(lambda: field(name).CalculatedItems().Add("Calc", {"Item": "=Tea+Milk*2", "Region": "=North-South"}[name]))
    for name in rows + columns:
        if chance(.12):
            attempt(lambda: setattr(field(name).PivotItems(1), "Visible", False))
        if chance(.12):
            attempt(lambda: setattr(field(name).PivotItems(2), "ShowDetail", False))
    for name in pages:
        if chance(.5):
            attempt(lambda: setattr(field(name), "CurrentPage", field(name).PivotItems(2).Name))
    for name, share, value in (("DisplayFieldCaptions", .12, False), ("CompactRowIndent", .2, 3), ("RowGrand", .12, False), ("ColumnGrand", .12, False),
                               ("GrandTotalName", .15, "All in all"), ("CompactLayoutRowHeader", .15, "Rows!"), ("NullString", .15, "-"),
                               ("InGridDropZones", .1, True), ("MergeLabels", .1, True)):
        if chance(share):
            put(pivot, name, value)
    if kind != "filter":
        return
    for name in rows + columns:
        if chance(.3):
            continue
        filters = field(name).PivotFilters
        if name == "Day":
            # Not those relative to the day of the refresh.
            number = R.choice([33, 34, 37, 38, 39, 40, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62])
            attempt(lambda: filters.Add2(number, None, "3/17/2020") if number <= 40 else filters.Add2(number, None))
        elif chance(.5):
            number = R.randrange(15, 27)
            attempt(lambda: filters.Add2(number, None, R.choice(["M", "S", "a", "T*", "?a", "Rice", "5"])))
        else:
            number = R.randrange(1, 13)
            limit = R.choice([1, 2]) if number < 3 else R.choice([20, 50]) if number < 5 else R.choice([20, 60])
            attempt(lambda: filters.Add2(number, pivot.DataFields(1), limit))


app = win32com.client.DispatchEx("Excel.Application")
try:
    app.DisplayAlerts = False
    app.AutomationSecurity = 3
    app.ScreenUpdating = False
    book = app.Workbooks.Add()
    book.CheckCompatibility = False
    book.Author = "ole2"
    data = book.Worksheets(1)
    data.Name = "Data"
    data.Range("A1:F25").Value = ROWS
    data.Range("D2:D25").NumberFormat = "m/d/yyyy"
    caches = {}
    for index, kind in enumerate(KINDS):
        version = R.choice([4, 5, 6, 6])
        sheet = book.Worksheets.Add(None, book.Worksheets(book.Worksheets.Count))
        sheet.Name = f"{kind}{index}"
        # Calculated items belong to the stored data, so those tables have data of their own.
        cache = None if kind == "calc" else caches.get(version)
        cache = cache or book.PivotCaches().Create(1, "Data!R1C1:R25C6", version)
        if kind != "calc":
            caches[version] = cache
        pivot = cache.CreatePivotTable(sheet.Range("B8"), f"P{index}", True, version)
        settle(pivot, kind)
        pivot.RefreshTable()
    book.SaveAs(os.path.join(OUT, "workbook-pivot-newer.xls"), 56)
    book.Close(False)
finally:
    for item in list(app.Workbooks):
        item.Close(False)
    app.Quit()
