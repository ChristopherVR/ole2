"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-pivot-cube-properties-fixture.py <empty folder>
(Windows, Excel, pywin32, and the ACE and MSOLAP providers that come with Office)
Makes pivot tables that show properties of members as columns or rows, on a local cube of 60 invented sales,
and a JSON file with what the cube says about itself and returns for each table. "Moved" is a second table
like "Rows" that Excel laid out again, and "Format" has a conditional format for a field behind a property.
The folder in the connections is replaced by a neutral one of the same length.
"""
import json
import os
import sys

import win32com.client as w

import pivot_cube_results as results
from pivot_cube_data import neutral
from pivot_cube_rich_data import make

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'workbook-pivot-cube-properties.xls')
D = os.path.abspath(sys.argv[1])
if os.listdir(D): sys.exit('the folder is not empty')
cub = make(D, 2, n=60)
U, PRICE, KIND, ITEM, YEAR, SHORT, CITY = '[Measures].[Units]', '[Measures].[Price]', '[Goods].[Kind]', '[Goods].[Item]', '[Time].[Yr]', '[Place].[Short]', '[Place].[City]'
AREAS = [f'[Place].[Short].[Area].&[{x}]' for x in ('North', 'South')]
MAYOR, PEOPLE, COUNTRY = '[Place].[Short].[Town].[Mayor]', '[Place].[Short].[Town].[People]', '[Place].[Short].[Area].[Country]'
OF_ITEM, OF_CITY = '[Goods].[Item].[Item].[Kind]', '[Place].[City].[City].[Region]'
ROWS = dict(rows=[SHORT], columns=[KIND], values=[U], open=AREAS, show=[MAYOR, PEOPLE])
CASES = [
    dict(ROWS, name='Rows'),
    dict(name='Tabular', rows=[CITY, KIND], columns=[], values=[U, PRICE], show=[OF_CITY], fields={'[Place].[City].[City]': dict(layout='tabular', subtotals=True)}),
    dict(name='Across', rows=[ITEM], columns=[SHORT], values=[U], open=AREAS[:1], show=[OF_ITEM, COUNTRY, MAYOR]),
    dict(name='Blank', rows=[YEAR, ITEM], columns=[], values=[U], show=[OF_ITEM], fields={'[Time].[Yr].[Yr]': dict(blankLines=True)}),
    dict(name='Format', rows=[CITY, KIND], columns=[], values=[U], show=[OF_CITY]),
    dict(name='Inner', rows=[SHORT], columns=[], values=[U], open=AREAS, show=[MAYOR], fields={'[Place].[Short].[Area]': dict(blankLines=True)}),
    dict(ROWS, name='Moved', rows=[KIND], columns=[SHORT]),
]
source, formats, _ = results.source(cub)
properties = results.propvalues(cub, source)
for case in CASES:
    found = results.results(cub, [(h, 2 if h == SHORT else 1, True) for h in case['rows'] + case['columns']], case['values'])
    case['cells'] = [(at, v) for at, v in found if all(m[0] in case.get('open', []) for path in at.values() for m in path[:-1])]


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
        moved = case['name'] == 'Moved'
        start = ROWS if moved else case
        for axis, names in ((1, start['rows']), (2, start['columns'])):
            for h in names: p.CubeFields(h).Orientation = axis
        for v in case['values']: p.AddDataField(p.CubeFields(v))
        for m in case.get('open', []): level(p, SHORT).PivotItems(m).DrilledDown = True
        for name, how in case.get('fields', {}).items():
            field = level(p, '.'.join(name.split('.')[:2]))
            if how.get('layout'): field.LayoutForm = 0
            if how.get('subtotals'): field.Subtotals = (True,) + (False,) * 11
            if how.get('blankLines'): field.LayoutBlankLine = True
        places = {}
        for name in case['show']:
            h = '.'.join(name.split('.')[:2])
            places[h] = places.get(h, 0) + 1
            p.CubeFields(h).AddMemberPropertyField(name, places[h], 3)
        if case['name'] == 'Format':
            rule = p.DataBodyRange.Cells(2, 1).FormatConditions.Add(1, 5, '=50')
            rule.ScopeType = 1
            rule.Interior.Color = 255
        if moved:
            p.CubeFields(KIND).Orientation = 1
            p.CubeFields(SHORT).Orientation = 2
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
