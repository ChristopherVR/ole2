"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-pivot-cube-rules-fixture.py <empty folder>
(Windows, Excel, pywin32, and the ACE and MSOLAP providers that come with Office)
Pivot tables on a local cube of invented sales with filters by label, value and largest members, a sort
by one column, a sort by totals and a conditional format. The tables whose names end in `after` started
out as the others and were changed in Excel. Excel stops when it has more than four of them open.
"""
import os
import sys

import win32com.client as w

from pivot_cube_data import make_cube, neutral

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'workbook-pivot-cube-rules.xls')
D = os.path.abspath(sys.argv[1])
cub = make_cube(D)
G, I, Y, R, U = '[Place].[Geo]', '[Goods].[Item]', '[Time].[Yr]', '[Place].[Region]', '[Measures].[Units]'
TOP_COUNT, VALUE_MORE, LABEL_NOT_BEGINS = 1, 9, 18
app = w.DispatchEx('Excel.Application')


def level(p, h, k=1):
    fields = p.CubeFields(h).PivotFields
    try: return fields.Item(k)
    except AttributeError: return fields(k)


def make(book, name, rows, columns, pages=()):
    s = book.Worksheets.Add(None, book.Worksheets(book.Worksheets.Count))
    s.Name = name
    c = book.PivotCaches().Create(2, None, 3)
    c.Connection = 'OLEDB;Provider=MSOLAP;Data Source=' + cub + ';Initial Catalog=Shop'
    c.CommandType, c.CommandText, c.MaintainConnection = 1, 'Sales', True
    p = c.CreatePivotTable(s.Range('B8'), name.replace(' ', ''), True, 3)
    for axis, names in ((1, rows), (2, columns), (3, pages)):
        for h in names: p.CubeFields(h).Orientation = axis
    p.AddDataField(p.CubeFields(U))
    return p


try:
    app.DisplayAlerts = False
    book = app.Workbooks.Add()
    book.CheckCompatibility = False
    book.BuiltinDocumentProperties('Author').Value = 'Test User'
    first = book.Worksheets(1).Name
    for name in ('Best', 'Best after'):
        p = make(book, name, [G], [I], [Y])
        level(p, G).DrilledDown = True
        level(p, Y).CurrentPageName = '[Time].[Yr].&[2020]'
        level(p, G, 2).PivotFilters.Add2(Type=TOP_COUNT, DataField=p.CubeFields(U), Value1=1)
        level(p, G).AutoSort(2, U, p.PivotColumnAxis.PivotLines(4), 1)
        format = p.DataBodyRange.Cells(2, 1).FormatConditions.Add(1, 5, '=50')
        format.Interior.Color = 65535
        format.ScopeType = 2
    level(p, Y).CurrentPageName = '[Time].[Yr].&[2021]'
    for name in ('Label', 'Label after'):
        p = make(book, name, [I], [R])
        level(p, I).PivotFilters.Add2(Type=LABEL_NOT_BEGINS, Value1='S')
        level(p, I).AutoSort(2, U)
        level(p, R).PivotFilters.Add2(Type=VALUE_MORE, DataField=p.CubeFields(U), Value1=250)
    p.CubeFields(Y).Orientation = 2
    book.Worksheets(first).Delete()
    if os.path.exists(OUT): os.remove(OUT)
    book.SaveAs(OUT, 56)
    book.Close(False)
finally:
    app.Quit()
    del app
neutral(OUT, D)
