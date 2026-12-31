"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-pivot-cube-fixture.py <empty folder>
(Windows, Excel, pywin32, and the ACE and MSOLAP providers that come with Office)
Makes a local cube of 60 invented sales in the folder and pivot tables on it. `Open` and `Closed` are as
Excel made them; `Open after` and `Closed after` started out the same and were changed in Excel. The
folder in the connections is replaced by a neutral one of the same length.
"""
import os
import sys

import win32com.client as w

from pivot_cube_data import make_cube, neutral

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'workbook-pivot-cube.xls')
D = os.path.abspath(sys.argv[1])
cub = make_cube(D)
G, I, Y, R1 = '[Place].[Geo]', '[Goods].[Item]', '[Time].[Yr]', '[Place].[Region]'
app = w.DispatchEx('Excel.Application')
try:
    app.DisplayAlerts = False
    book = app.Workbooks.Add()
    book.CheckCompatibility = False
    book.BuiltinDocumentProperties('Author').Value = 'Test User'
    first = book.Worksheets(1).Name
    level = lambda p, h, k=1: p.CubeFields(h).PivotFields(k)
    def make(name, rows, columns, pages=()):
        s = book.Worksheets.Add(None, book.Worksheets(book.Worksheets.Count))
        s.Name = name
        c = book.PivotCaches().Create(2, None, 3)
        c.Connection = 'OLEDB;Provider=MSOLAP;Data Source=' + cub + ';Initial Catalog=Shop'
        c.CommandType, c.CommandText, c.MaintainConnection = 1, 'Sales', True
        p = c.CreatePivotTable(s.Range('B8'), name.replace(' ', ''), True, 3)
        for axis, names in ((1, rows), (2, columns), (3, pages)):
            for h in names: p.CubeFields(h).Orientation = axis
        p.AddDataField(p.CubeFields('[Measures].[Units]'))
        return p
    for name in ('Open', 'Open after'):
        p = make(name, [G], [I], [Y])
        level(p, G).DrilledDown = True
        level(p, Y).CurrentPageName = '[Time].[Yr].&[2020]'
    level(p, G).DrilledDown = False
    level(p, G).PivotItems(G + '.[Region Level].&[North]').DrilledDown = True
    level(p, Y).CurrentPageName = '[Time].[Yr].&[2021]'
    for name in ('Closed', 'Closed after'):
        p = make(name, [R1, I], [Y])
        level(p, R1).PivotItems(R1 + '.&[North]').DrilledDown = False
    for h in (R1, I, Y): p.CubeFields(h).Orientation = 0
    for h, axis in ((Y, 1), (G, 1), (I, 3)): p.CubeFields(h).Orientation = axis
    p.CubeFields('[Measures].[Price]').Orientation = 4
    p.DataPivotField.Orientation = 1
    book.Worksheets(first).Delete()
    if os.path.exists(OUT): os.remove(OUT)
    book.SaveAs(OUT, 56)
    book.Close(False)
finally:
    app.Quit()
    del app
neutral(OUT, D)
