"""Makes a local cube of invented sales with two measure groups, member properties, calculated members, named
sets and a key indicator, for the generator of new pivot tables on cubes.
Needs the ACE and MSOLAP providers that come with Office.
"""
import os
import random

import win32com.client as w
from xml.sax.saxutils import escape as X

"""Rich local cubes of invented data. make(folder, seed, **options) -> path"""
import os, random, sys
import win32com.client as w
from xml.sax.saxutils import escape as X
T='http://www.w3.org/2001/XMLSchema'; A='http://schemas.microsoft.com/analysisservices/2003/engine'
COLS=[('ID','int','INTEGER'),('Country','string','TEXT(30)'),('Region','string','TEXT(30)'),('City','string','TEXT(30)'),('Mayor','string','TEXT(30)'),('People','int','INTEGER'),
 ('Kind','string','TEXT(30)'),('Item','string','TEXT(30)'),('Yr','int','INTEGER'),('Qtr','string','TEXT(30)'),('Mon','string','TEXT(30)'),('Units','double','DOUBLE'),('Price','double','DOUBLE'),('Cost','double','DOUBLE')]
def rows(seed,n=140):
    R=random.Random(seed)
    P={'Norland':{'North':['Oslo','Bergen'],'West':['Moss']},'Sudland':{'South':['Rome','Bari','Lecce'],'East':['Riga','Tartu']}}
    G={'Drink':['Tea','Milk','Cocoa'],'Food':['Rice','Salt']}
    if seed%2: G['Drink'][2]='Café'; P['Sudland']['East'][1]='Ōsaka'
    cities={}
    for c,rs in P.items():
        for r,cs in rs.items():
            for t in cs: cities[t]=(c,r,'M'+t[0]+str(R.randint(1,3)),R.randint(1,9)*100)
    items={i:k for k,l in G.items() for i in l}
    out=[]
    for i in range(n):
        t=R.choice(list(cities)); it=R.choice(list(items)); y=R.choice([2019,2020,2021]); q=R.randint(1,4); m=(q-1)*3+R.randint(1,2)
        c,r,ma,si=cities[t]
        if R.random()<.0: continue
        out.append((i+1,c,r,t,ma,si,items[it],it,y,f'Q{q} {y}',f'{y}-{m:02d}',R.randint(1,60),R.choice([1,1.5,2.25,4]),round(R.random()*20,2)))
    return out
def make(folder,seed=1,script='',kpi='',n=140,default='',extra_dims='',noall=False,cubename='Sales'):
    os.makedirs(folder,exist_ok=True)
    acc=os.path.join(folder,'sales.accdb'); cub=os.path.join(folder,'sales.cub')
    for f in (acc,cub):
        if os.path.exists(f): os.remove(f)
    cat=w.Dispatch('ADOX.Catalog'); cat.Create('Provider=Microsoft.ACE.OLEDB.12.0;Data Source='+acc); c=cat.ActiveConnection
    c.Execute('CREATE TABLE Sales ('+', '.join(f'{a} {b}' for a,_,b in COLS)+')')
    data=rows(seed,n)
    for r in data: c.Execute('INSERT INTO Sales VALUES ('+','.join("'"+str(v)+"'" if isinstance(v,str) else str(v) for v in r)+')')
    c.Close(); del c,cat
    schema='<xs:schema id="v" xmlns="" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:msdata="urn:schemas-microsoft-com:xml-msdata" xmlns:msprop="urn:schemas-microsoft-com:xml-msprop"><xs:element name="v" msdata:IsDataSet="true"><xs:complexType><xs:choice minOccurs="0" maxOccurs="unbounded"><xs:element name="Sales" msprop:DbTableName="Sales" msprop:TableType="Table"><xs:complexType><xs:sequence>'+''.join(f'<xs:element name="{a}" msprop:DbColumnName="{a}" type="xs:{t}" minOccurs="0"/>' for a,t,_ in COLS)+'</xs:sequence></xs:complexType></xs:element></xs:choice></xs:complexType></xs:element></xs:schema>'
    ty={'int':'Integer','string':'WChar','double':'Double'}; types={a:ty[t] for a,t,_ in COLS}
    src=lambda a:f'<Source xsi:type="ColumnBinding"><TableID>Sales</TableID><ColumnID>{a}</ColumnID></Source>'
    size=lambda t:'<DataSize>30</DataSize>' if t=='WChar' else ''
    key=lambda a:f'<KeyColumns><KeyColumn><DataType>{types[a]}</DataType>{size(types[a])}{src(a)}</KeyColumn></KeyColumns>'
    nam=lambda a:f'<NameColumn><DataType>WChar</DataType><DataSize>30</DataSize>{src(a)}</NameColumn>'
    def attr(a,k=False,rel=(),hidden=False,noagg=False,dflt=''):
        return (f'<Attribute><ID>{a}</ID><Name>{a}</Name>'+('<Usage>Key</Usage>' if k else '')+key(a)+nam(a)
          +('<AttributeRelationships>'+''.join(f'<AttributeRelationship><AttributeID>{r}</AttributeID><Name>{r}</Name></AttributeRelationship>' for r in rel)+'</AttributeRelationships>' if rel else '')
          +'<OrderBy>'+('Key' if types[a]=='Integer' else 'Name')+'</OrderBy>'
          +(f'<DefaultMember>{X(dflt)}</DefaultMember>' if dflt else '')
          +('<IsAggregatable>false</IsAggregatable>' if noagg else '')
          +('<AttributeHierarchyEnabled>false</AttributeHierarchyEnabled>' if hidden else '')+'</Attribute>')
    def hier(i,levels): return f'<Hierarchy><ID>{i}</ID><Name>{i}</Name><Levels>'+''.join(f'<Level><ID>L{k}</ID><Name>{n}</Name><SourceAttributeID>{a}</SourceAttributeID></Level>' for k,(n,a) in enumerate(levels))+'</Levels></Hierarchy>'
    def dim(i,attrs,hs=''): return f'<Dimension><ID>{i}</ID><Name>{i}</Name><Source xsi:type="DataSourceViewBinding"><DataSourceViewID>v</DataSourceViewID></Source><UnknownMember>None</UnknownMember><ErrorConfiguration><KeyDuplicate>IgnoreError</KeyDuplicate></ErrorConfiguration><Attributes>{attrs}</Attributes>'+(f'<Hierarchies>{hs}</Hierarchies>' if hs else '')+'</Dimension>'
    dims=(dim('Place',attr('City',k=True,rel=['Region','Mayor','People'])+attr('Region',rel=['Country'])+attr('Country')+attr('Mayor',hidden=True)+attr('People',hidden=True),
              hier('Geo',[('Country Level','Country'),('Region Level','Region'),('City Level','City')])+hier('Short',[('Area','Region'),('Town','City')]))
         +dim('Goods',attr('Item',k=True,rel=['Kind'])+attr('Kind'),hier('Kinds',[('Kind Level','Kind'),('Item Level','Item')]))
         +dim('Time',attr('Mon',k=True,rel=['Qtr'])+attr('Qtr',rel=['Yr'])+attr('Yr',noagg=noall,dflt=default),hier('Calendar',[('Year','Yr'),('Quarter','Qtr'),('Month','Mon')]) if not noall else ''))
    cd=lambda i,attrs,hs:f'<Dimension><ID>{i}</ID><Name>{i}</Name><DimensionID>{i}</DimensionID><Attributes>'+''.join(f'<Attribute><AttributeID>{a}</AttributeID></Attribute>' for a in attrs)+'</Attributes>'+('<Hierarchies>'+''.join(f'<Hierarchy><HierarchyID>{h}</HierarchyID></Hierarchy>' for h in hs)+'</Hierarchies>' if hs else '')+'</Dimension>'
    gd=lambda i,k,more:f'<Dimension xsi:type="RegularMeasureGroupDimension"><CubeDimensionID>{i}</CubeDimensionID><Attributes><Attribute><AttributeID>{k}</AttributeID>{key(k)}<Type>Granularity</Type></Attribute>'+''.join(f'<Attribute><AttributeID>{a}</AttributeID></Attribute>' for a in more)+'</Attributes></Dimension>'
    meas=lambda i,fn,fmt,s,folder='':f'<Measure><ID>{i}</ID><Name>{i}</Name><AggregateFunction>{fn}</AggregateFunction><DataType>{"Integer" if fn=="Count" else "Double"}</DataType><Source><DataType>{"Integer" if fn=="Count" else "Double"}</DataType><Source xsi:type="{"RowBinding" if fn=="Count" else "ColumnBinding"}"><TableID>Sales</TableID>{"" if fn=="Count" else f"<ColumnID>{s}</ColumnID>"}</Source></Source><FormatString>{fmt}</FormatString>{f"<DisplayFolder>{folder}</DisplayFolder>" if folder else ""}</Measure>'
    gdims=gd('Place','City',['Region','Country','Mayor','People'])+gd('Goods','Item',['Kind'])+gd('Time','Mon',['Qtr','Yr'])
    part='<StorageMode>Molap</StorageMode><Dimensions>'+gdims+'</Dimensions><Partitions><Partition><ID>P</ID><Name>P</Name><Source xsi:type="DsvTableBinding"><DataSourceViewID>v</DataSourceViewID><TableID>Sales</TableID></Source><StorageMode>Molap</StorageMode></Partition></Partitions>'
    groups=f'<MeasureGroup><ID>Sales</ID><Name>Sales</Name><Measures>'+meas('Units','Sum','#,##0','Units')+meas('Price','Max','#,##0.00','Price')+meas('Rows','Count','#,##0','')+'</Measures>'+part+'</MeasureGroup>'
    groups+=f'<MeasureGroup><ID>Costs</ID><Name>Costs</Name><Measures>'+meas('Cost','Sum','Currency','Cost','Money')+'</Measures>'+part+'</MeasureGroup>'
    mdx='<MdxScripts><MdxScript><ID>MdxScript</ID><Name>MdxScript</Name><Commands><Command><Text>'+X('CALCULATE;\n'+script)+'</Text></Command></Commands></MdxScript></MdxScripts>' if script or kpi else ''
    kpis='<Kpis>'+kpi+'</Kpis>' if kpi else ''
    cube=f'<Cube><ID>{cubename}</ID><Name>{cubename}</Name><Dimensions>'+cd('Place',['City','Region','Country','Mayor','People'],['Geo','Short'])+cd('Goods',['Item','Kind'],['Kinds'])+cd('Time',['Mon','Qtr','Yr'],[] if noall else ['Calendar'])+f'</Dimensions><MeasureGroups>{groups}</MeasureGroups><Source><DataSourceViewID>v</DataSourceViewID></Source>{mdx}{kpis}</Cube>'
    db=f'<Database xmlns:xsd="{T}" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><ID>Shop</ID><Name>Shop</Name><Language>1033</Language><Collation>Latin1_General_CI_AS</Collation><DataSources><DataSource xsi:type="RelationalDataSource"><ID>d</ID><Name>d</Name><ConnectionString>Provider=Microsoft.ACE.OLEDB.12.0;Data Source={acc}</ConnectionString><ImpersonationInfo><ImpersonationMode>ImpersonateServiceAccount</ImpersonationMode></ImpersonationInfo></DataSource></DataSources><DataSourceViews><DataSourceView><ID>v</ID><Name>v</Name><DataSourceID>d</DataSourceID><Schema>{schema}</Schema></DataSourceView></DataSourceViews><Dimensions>{dims}</Dimensions><Cubes>{cube}</Cubes></Database>'
    o=w.Dispatch('ADODB.Connection'); o.Open('Provider=MSOLAP;Data Source='+cub)
    def run(x):
        try: o.Execute(x)
        except Exception as e: print('ERR',[x.Description[:600] for x in o.Errors]); raise SystemExit(1)
    run(f'<Create AllowOverwrite="true" xmlns="{A}"><ObjectDefinition>{db}</ObjectDefinition></Create>')
    run(f'<Process xmlns="{A}"><Type>ProcessFull</Type><Object><DatabaseID>Shop</DatabaseID></Object></Process>')
    o.Close()
    return cub
SCRIPT='''CREATE MEMBER CURRENTCUBE.[Measures].[Margin] AS [Measures].[Units]-[Measures].[Cost], FORMAT_STRING='#,##0.0', VISIBLE=1, ASSOCIATED_MEASURE_GROUP='Costs';
CREATE MEMBER CURRENTCUBE.[Goods].[Item].[All].[Hot] AS [Goods].[Item].&[Tea]+[Goods].[Item].&[Rice], VISIBLE=1;
CREATE SET CURRENTCUBE.[Big Towns] AS {[Place].[City].&[Oslo],[Place].[City].&[Rome]};
CREATE SET CURRENTCUBE.[Pairs] AS {([Place].[Region].&[North],[Goods].[Item].&[Tea]),([Place].[Region].&[South],[Goods].[Item].&[Milk])};
'''
KPI='<Kpi><ID>Growth</ID><Name>Growth</Name><AssociatedMeasureGroupID>Sales</AssociatedMeasureGroupID><Value>[Measures].[Units]</Value><Goal>1000</Goal><Status>case when [Measures].[Units]&gt;500 then 1 when [Measures].[Units]&gt;200 then 0 else -1 end</Status><Trend>case when [Measures].[Units]&gt;500 then 1 else -1 end</Trend><TrendGraphic>Standard Arrow</TrendGraphic><StatusGraphic>Traffic Light</StatusGraphic></Kpi>'
