"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-pivot-cube-new-fixture.py <empty folder>
(Windows, Excel, pywin32, and the ACE and MSOLAP providers that come with Office)
Makes pivot tables with named sets, a key indicator, a calculated measure and member, member properties and
two hierarchies of one dimension on a local cube of 140 invented sales, and a JSON file with what the cube
says about itself and returns for each table. The tests make the same tables from that file. The folder in
the connections is replaced by a neutral one of the same length.
"""
import json
import os
import sys

import win32com.client as w

import pivot_cube_results as results
from pivot_cube_data import neutral
from pivot_cube_rich_data import KPI, SCRIPT, make

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'workbook-pivot-cube-new.xls')
D = os.path.abspath(sys.argv[1])
if os.listdir(D): sys.exit('the folder is not empty')
cub = make(D, 2, script=SCRIPT, kpi=KPI)
U, KIND, ITEM, YEAR, GEO, REGION = '[Measures].[Units]', '[Goods].[Kind]', '[Goods].[Item]', '[Time].[Yr]', '[Place].[Geo]', '[Place].[Region]'
NORLAND = '[Place].[Geo].[Country Level].&[Norland]'
CASES = [
    dict(name='Set', rows=['[Big Towns]'], columns=[YEAR], values=[U]),
    dict(name='Pairs', rows=['[Pairs]'], columns=[], values=[U, '[Measures].[Margin]']),
    dict(name='Growth', rows=[KIND], columns=[], values=[U, '[Measures].[Growth Goal]', '[Measures].[Growth Status]']),
    dict(name='Twice', rows=[GEO], columns=[REGION], values=[U], open=[NORLAND], pages={YEAR: ['[Time].[Yr].&[2020]', '2020']}),
    dict(name='Hot', rows=[ITEM], columns=[], values=[U], calculated=True),
]
source, formats, _ = results.source(cub)
properties = results.propvalues(cub, source)
for case in CASES:
    results.CALC[0] = case.get('calculated', False)
    where = 'WHERE (' + ','.join(m[0] for m in case['pages'].values()) + ')' if case.get('pages') else ''
    found = results.results(cub, [(h, 3 if h == GEO else 1, True) for h in case['rows'] + case['columns']], case['values'], where)
    case['cells'] = [(at, v) for at, v in found if all(m[0] in case.get('open', []) for path in at.values() for m in path[:-1]) or not case.get('open')]


def level(p, h, k=1):
    fields = p.CubeFields(h).PivotFields
    try: return fields.Item(k)
    except AttributeError: return fields(k)


app = w.DispatchEx('Excel.Application')
try:
    app.DisplayAlerts = False
    book = app.Workbooks.Add()
    book.CheckCompatibility = False
    book.BuiltinDocumentProperties('Author').Value = 'Test User'
    first = book.Worksheets(1).Name
    for case in CASES:
        s = book.Worksheets.Add(None, book.Worksheets(book.Worksheets.Count))
        s.Name = case['name']
        c = book.PivotCaches().Create(2, None, 3)
        c.Connection = source['connection']
        c.CommandType, c.CommandText, c.MaintainConnection = 1, 'Sales', True
        p = c.CreatePivotTable(s.Range('B8'), case['name'], True, 3)
        for axis, names in ((1, case['rows']), (2, case['columns']), (3, case.get('pages', {}))):
            for h in names: p.CubeFields(h).Orientation = axis
        for v in case['values']: p.AddDataField(p.CubeFields(v))
        for h, m in case.get('pages', {}).items(): level(p, h).CurrentPageName = m[0]
        for m in case.get('open', []): level(p, GEO).PivotItems(m).DrilledDown = True
        if case.get('calculated'): p.ViewCalculatedMembers = True
        # More than a few connections at once make Excel wait for ever.
        p.PivotCache().MaintainConnection = False
    book.Worksheets(first).Delete()
    if os.path.exists(OUT): os.remove(OUT)
    book.SaveAs(OUT, 56)
    book.Close(False)
finally:
    app.Quit()
    del app
neutral(OUT, D)
source['connection'] = 'OLEDB;Provider=MSOLAP;Data Source=C:\\Cubes\\sales.cub;Initial Catalog=Shop'
with open(OUT.replace('.xls', '.json'), 'w', encoding='utf-8', newline='\n') as out:
    json.dump(dict(source=source, formats=formats, properties=properties, tables=CASES), out, ensure_ascii=False, separators=(',', ':'))
