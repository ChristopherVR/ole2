"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-pivot-cube-fixture.py <empty folder>
(Windows, Excel, pywin32, and the ACE and MSOLAP providers that come with Office)
Makes a local cube of 60 invented sales in the folder and pivot tables on it. `Open` and `Closed` are as
Excel made them; `Open after` and `Closed after` started out the same and were changed in Excel. The
folder in the connections is replaced by a neutral one of the same length.
"""
import os
import random
import sys

import win32com.client as w

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'workbook-pivot-cube.xls')
D = os.path.abspath(sys.argv[1])
acc = os.path.join(D, 'sales.accdb')
cub = os.path.join(D, 'sales.cub')
if os.path.exists(acc) or os.path.exists(cub): sys.exit('the folder is not empty')
cat=w.Dispatch('ADOX.Catalog'); cat.Create('Provider=Microsoft.ACE.OLEDB.12.0;Data Source='+acc); c=cat.ActiveConnection
c.Execute('CREATE TABLE Sales (ID INTEGER, Region TEXT(20), City TEXT(20), Item TEXT(20), Yr INTEGER, Units DOUBLE, Price DOUBLE)')
R = random.Random(4); C={'North':['Oslo','Bergen'],'South':['Rome','Bari','Lecce'],'East':['Riga']}
for i in range(60):
    r=R.choice(list(C)); 
    c.Execute(f"INSERT INTO Sales VALUES ({i+1},'{r}','{R.choice(C[r])}','{R.choice(['Tea','Milk','Rice','Salt'])}',{R.choice([2019,2020,2021])},{3+(i*7)%41},{1.5*(i%5)+1})")
c.Close(); del c,cat
T='http://www.w3.org/2001/XMLSchema'; A='http://schemas.microsoft.com/analysisservices/2003/engine'
col=lambda n,t,x='':f'<xs:element name="{n}" msdata:ReadOnly="false" type="xs:{t}" minOccurs="0" xmlns:msdata="urn:schemas-microsoft-com:xml-msdata"/>'
schema='<xs:schema id="v" xmlns="" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:msdata="urn:schemas-microsoft-com:xml-msdata" xmlns:msprop="urn:schemas-microsoft-com:xml-msprop"><xs:element name="v" msdata:IsDataSet="true"><xs:complexType><xs:choice minOccurs="0" maxOccurs="unbounded"><xs:element name="Sales" msprop:DbTableName="Sales" msprop:TableType="Table"><xs:complexType><xs:sequence>'+''.join(f'<xs:element name="{n}" msprop:DbColumnName="{n}" type="xs:{t}" minOccurs="0"/>' for n,t in (('ID','int'),('Region','string'),('City','string'),('Item','string'),('Yr','int'),('Units','double'),('Price','double')))+'</xs:sequence></xs:complexType></xs:element></xs:choice></xs:complexType></xs:element></xs:schema>'
key=lambda n,t:f'<KeyColumns><KeyColumn><DataType>{t}</DataType>{"<DataSize>20</DataSize>" if t=="WChar" else ""}<Source xsi:type="ColumnBinding"><TableID>Sales</TableID><ColumnID>{n}</ColumnID></Source></KeyColumn></KeyColumns>'
nam=lambda n:f'<NameColumn><DataType>WChar</DataType><DataSize>20</DataSize><Source xsi:type="ColumnBinding"><TableID>Sales</TableID><ColumnID>{n}</ColumnID></Source></NameColumn>'
def attr(n,t='WChar',k=False,rel=()):
    return f'<Attribute><ID>{n}</ID><Name>{n}</Name>{"<Usage>Key</Usage>" if k else ""}{key(n,t)}{nam(n)}'+('<AttributeRelationships>'+''.join(f'<AttributeRelationship><AttributeID>{r}</AttributeID><Name>{r}</Name></AttributeRelationship>' for r in rel)+'</AttributeRelationships>' if rel else '')+'<OrderBy>Name</OrderBy></Attribute>'
def dim(i,attrs,h=''): return f'<Dimension><ID>{i}</ID><Name>{i}</Name><Source xsi:type="DataSourceViewBinding"><DataSourceViewID>v</DataSourceViewID></Source><UnknownMember>None</UnknownMember><ErrorConfiguration><KeyDuplicate>IgnoreError</KeyDuplicate></ErrorConfiguration><Attributes>{attrs}</Attributes>{h}</Dimension>'
dims=dim('Place',attr('City',k=True,rel=['Region'])+attr('Region'),'<Hierarchies><Hierarchy><ID>Geo</ID><Name>Geo</Name><Levels><Level><ID>L1</ID><Name>Region Level</Name><SourceAttributeID>Region</SourceAttributeID></Level><Level><ID>L2</ID><Name>City Level</Name><SourceAttributeID>City</SourceAttributeID></Level></Levels></Hierarchy></Hierarchies>')+dim('Goods',attr('Item',k=True))+dim('Time',attr('Yr','Integer',k=True))
cd=lambda i,attrs:f'<Dimension><ID>{i}</ID><Name>{i}</Name><DimensionID>{i}</DimensionID><Attributes>'+''.join(f'<Attribute><AttributeID>{a}</AttributeID></Attribute>' for a in attrs)+'</Attributes>'+('<Hierarchies><Hierarchy><HierarchyID>Geo</HierarchyID></Hierarchy></Hierarchies>' if i=='Place' else '')+'</Dimension>'
gd=lambda i,k,t,more='':f'<Dimension xsi:type="RegularMeasureGroupDimension"><CubeDimensionID>{i}</CubeDimensionID><Attributes><Attribute><AttributeID>{k}</AttributeID>{key(k,t)}<Type>Granularity</Type></Attribute>{more}</Attributes></Dimension>'
meas=lambda i,n,fn,fmt,src:f'<Measure><ID>{i}</ID><Name>{n}</Name><AggregateFunction>{fn}</AggregateFunction><DataType>{"Integer" if fn=="Count" else "Double"}</DataType><Source><DataType>{"Integer" if fn=="Count" else "Double"}</DataType><Source xsi:type="{"RowBinding" if fn=="Count" else "ColumnBinding"}"><TableID>Sales</TableID>{"" if fn=="Count" else f"<ColumnID>{src}</ColumnID>"}</Source></Source><FormatString>{fmt}</FormatString></Measure>'
cube='<Cube><ID>Sales</ID><Name>Sales</Name><Dimensions>'+cd('Place',['City','Region'])+cd('Goods',['Item'])+cd('Time',['Yr'])+'</Dimensions><MeasureGroups><MeasureGroup><ID>Sales</ID><Name>Sales</Name><Measures>'+meas('Units','Units','Sum','#,##0','Units')+meas('Price','Price','Max','#,##0.00','Price')+meas('Rows','Rows','Count','#,##0','')+'</Measures><StorageMode>Molap</StorageMode><Dimensions>'+gd('Place','City','WChar','<Attribute><AttributeID>Region</AttributeID></Attribute>')+gd('Goods','Item','WChar')+gd('Time','Yr','Integer')+'</Dimensions><Partitions><Partition><ID>P</ID><Name>P</Name><Source xsi:type="DsvTableBinding"><DataSourceViewID>v</DataSourceViewID><TableID>Sales</TableID></Source><StorageMode>Molap</StorageMode></Partition></Partitions></MeasureGroup></MeasureGroups><Source><DataSourceViewID>v</DataSourceViewID></Source></Cube>'
db=f'<Database xmlns:xsd="{T}" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><ID>Shop</ID><Name>Shop</Name><Language>1033</Language><Collation>Latin1_General_CI_AS</Collation><DataSources><DataSource xsi:type="RelationalDataSource"><ID>d</ID><Name>d</Name><ConnectionString>Provider=Microsoft.ACE.OLEDB.12.0;Data Source={acc}</ConnectionString><ImpersonationInfo><ImpersonationMode>ImpersonateServiceAccount</ImpersonationMode></ImpersonationInfo></DataSource></DataSources><DataSourceViews><DataSourceView><ID>v</ID><Name>v</Name><DataSourceID>d</DataSourceID><Schema>{schema}</Schema></DataSourceView></DataSourceViews><Dimensions>{dims}</Dimensions><Cubes>{cube}</Cubes></Database>'
o=w.Dispatch('ADODB.Connection'); o.Open('Provider=MSOLAP;Data Source='+cub)
def run(x):
    try: o.Execute(x); print('ok')
    except Exception as e: print('ERR',[x.Description[:250] for x in o.Errors]); sys.exit()
run(f'<Create AllowOverwrite="true" xmlns="{A}"><ObjectDefinition>{db}</ObjectDefinition></Create>')
run(f'<Process xmlns="{A}"><Type>ProcessFull</Type><Object><DatabaseID>Shop</DatabaseID></Object></Process>')
o.Close()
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
data = open(OUT, 'rb').read()
old = (D + os.sep).encode('latin1')
new = b'C:\\Cubes\\'
new += b'x' * (len(old) - len(new) - 1) + b'\\'
if old not in data: sys.exit('the connection is not where it was expected')
open(OUT, 'wb').write(data.replace(old, new))
