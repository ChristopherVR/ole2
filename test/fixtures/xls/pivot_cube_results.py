"""What a caller of this package would ask a cube for: its hierarchies and the results of a table. Through ADO MD."""
import win32com.client as w, itertools, re
SCH=dict(cubes=32,dims=33,hier=34,levels=35,measures=36,props=37,members=38,sets=43)
def connect(cub):
    c=w.Dispatch('ADODB.Connection'); c.Open('Provider=MSOLAP;Data Source='+cub+';Initial Catalog=Shop'); return c
def rows(c,which,cube=None):
    rs=c.OpenSchema(SCH[which]); names=[f.Name for f in rs.Fields]; out=[]
    while not rs.EOF:
        r={n:rs.Fields(n).Value for n in names}
        if cube is None or r.get('CUBE_NAME')==cube: out.append(r)
        rs.MoveNext()
    return out
def kpis(c,cube):
    rs=w.Dispatch('ADODB.Recordset')
    try: rs.Open('SELECT * FROM $SYSTEM.MDSCHEMA_KPIS',c)
    except Exception as e: return []
    names=[f.Name for f in rs.Fields]; out=[]
    while not rs.EOF:
        r={n:rs.Fields(n).Value for n in names}
        if r['CUBE_NAME']==cube: out.append(r)
        rs.MoveNext()
    return out
CALC=[False]
SETS={'[Big Towns]':1,'[Pairs]':2}
GR={'Traffic Light':7,'Standard Arrow':5}
def source(cub,cube='Sales'):
    c=connect(cub); H=[]
    dims=[d for d in rows(c,'dims',cube)]
    levels=rows(c,'levels',cube); props=rows(c,'props',cube)
    for h in rows(c,'hier',cube):
        n=h['HIERARCHY_UNIQUE_NAME']
        if n=='[Measures]': continue
        o=h['HIERARCHY_ORIGIN'] or 0
        ls=sorted([l for l in levels if l['HIERARCHY_UNIQUE_NAME']==n and l['LEVEL_TYPE']!=1],key=lambda l:l['LEVEL_NUMBER'])
        item=dict(name=n,caption=h['HIERARCHY_CAPTION'],kind='attribute' if o&2 else 'hierarchy',all=h['ALL_MEMBER'] or None,dimension=h['DIMENSION_UNIQUE_NAME'])
        if h['DEFAULT_MEMBER']!=h['ALL_MEMBER']: item['default']=h['DEFAULT_MEMBER']
        if o&4: item['key']=True
        if h.get('DIMENSION_TYPE')==1: item['time']=True
        item['levels']=[]
        for l in ls:
            ps=sorted([p for p in props if p['LEVEL_UNIQUE_NAME']==l['LEVEL_UNIQUE_NAME'] and p['PROPERTY_TYPE']&1 and p.get('PROPERTY_IS_VISIBLE',True) and p['PROPERTY_CONTENT_TYPE']==0 and p.get('PROPERTY_ORIGIN')!=4],key=lambda p:p['PROPERTY_NAME'])
            e=dict(name=l['LEVEL_UNIQUE_NAME'],caption=l['LEVEL_CAPTION'])
            if ps: e['properties']=[dict(name=l['LEVEL_UNIQUE_NAME']+'.['+p['PROPERTY_NAME']+']',caption=p['PROPERTY_CAPTION']) for p in ps]
            item['levels'].append(e)
        H.append(item)
    K=kpis(c,cube); ks={}
    for k in K:
        for part,f,g in (('goal','KPI_GOAL',None),('status','KPI_STATUS','KPI_STATUS_GRAPHIC'),('trend','KPI_TREND','KPI_TREND_GRAPHIC'),('value','KPI_VALUE',None)):
            if k[f]: ks[k[f]]=(k,GR.get(k[g]) if g else None,part)
    ms=rows(c,'measures',cube)
    fmt={}
    for m in ms:
        i=dict(name=m['MEASURE_UNIQUE_NAME'],caption=m['MEASURE_CAPTION'],kind='measure')
        if m.get('MEASURE_DISPLAY_FOLDER'): i['folder']=m['MEASURE_DISPLAY_FOLDER']
        if m.get('MEASUREGROUP_NAME'): i['group']=m['MEASUREGROUP_NAME']
        H.append(i); fmt[i['name']]={'Currency':'[$$-409]#,##0.00_);\\([$$-409]#,##0.00\\)'}.get(m.get('DEFAULT_FORMAT_STRING'),m.get('DEFAULT_FORMAT_STRING'))
    for m in rows(c,'sets',cube):
        i=dict(name='['+m['SET_NAME']+']',caption=m.get('SET_CAPTION') or m['SET_NAME'],kind='set')
        if ',' not in m['DIMENSIONS']: i['of']=m['DIMENSIONS']; i['levels']=[dict(name=i['name'],caption=i['caption'])]
        else: i['levels']=[dict(name=i['name']+'.'+x,caption=[d['DIMENSION_CAPTION'] for d in dims if d['DIMENSION_UNIQUE_NAME']==x.split('.')[0]][0]) for x in m['DIMENSIONS'].split(',')]
        if m.get('SET_DISPLAY_FOLDER'): i['folder']=m['SET_DISPLAY_FOLDER']
        H.append(i)
    for k in K:
        v=k['KPI_VALUE']
        H.insert(max(i for i,x in enumerate(H) if x['kind']=='measure')+1,dict(name='[Measures].[___'+k['KPI_NAME']+' Value]',caption=k['KPI_CAPTION'],kind='measure',hidden=True,group=k['MEASUREGROUP_NAME']))
        ind={'value':v}; at=max(i for i,x in enumerate(H) if x['kind']=='measure')+1
        new=[]
        # the provider lists the value once more under a name of its own
        for f,p,g in (('KPI_GOAL','goal',None),('KPI_STATUS','status','KPI_STATUS_GRAPHIC'),('KPI_TREND','trend','KPI_TREND_GRAPHIC')):
            if not k[f]: continue
            ind[p]=k[f]; e=dict(name=k[f],caption=f"{k['KPI_CAPTION']} ({p.title()})",kind='measure',hidden=True,group=k['MEASUREGROUP_NAME'])
            if g: e['icons']=GR[k[g]]
            new.append(e)
        H[at:at]=new
        H.append(dict(name=k['KPI_NAME'],caption=k['KPI_CAPTION'],kind='kpi',group=k['MEASUREGROUP_NAME'],indicator=ind))
    groups=[]
    rs=w.Dispatch('ADODB.Recordset'); rs.Open('SELECT * FROM $SYSTEM.MDSCHEMA_MEASUREGROUP_DIMENSIONS',c)
    g={}
    while not rs.EOF:
        if rs.Fields('CUBE_NAME').Value==cube: g.setdefault(rs.Fields('MEASUREGROUP_NAME').Value,[]).append(rs.Fields('DIMENSION_UNIQUE_NAME').Value)
        rs.MoveNext()
    mm={}
    for r in rows(c,'members',cube): mm.setdefault(r['LEVEL_UNIQUE_NAME'],[]).append(((r['MEMBER_TYPE']==4,r['MEMBER_ORDINAL']),r['MEMBER_UNIQUE_NAME'],r['MEMBER_CAPTION']))
    for h in H:
        for l in h.get('levels',[]):
            if l['name'] in mm: l['members']=[dict(name=a,caption=b) for _,a,b in sorted(mm[l['name']])]
    c.Close()
    return dict(cube=cube,connection='OLEDB;Provider=MSOLAP;Data Source='+cub+';Initial Catalog=Shop',hierarchies=H,
        dimensions=[dict(name=d['DIMENSION_UNIQUE_NAME'],caption=d['DIMENSION_CAPTION']) for d in dims if d['DIMENSION_UNIQUE_NAME']!='[Measures]'],
        measureGroups=[dict(name=k,caption=k,dimensions=v) for k,v in g.items()]),fmt,K
def propvalues(cub,src,cube='Sales'):
    """{member: {unique name of the property: value}}"""
    cn=connect(cub); out={}
    for h in src['hierarchies']:
        for l in h.get('levels',[]):
            ps=l.get('properties')
            if not ps: continue
            cs=w.Dispatch('ADOMD.Cellset')
            cs.Open('SELECT {'+l['name']+'.Members} DIMENSION PROPERTIES '+','.join(p['name'] for p in ps)+' ON 0 FROM ['+cube+']',cn)
            P=cs.Axes(0).Positions
            for i in range(P.Count):
                m=P(i).Members(0); vals={}
                for k in range(m.Properties.Count):
                    x=m.Properties(k)
                    for p in ps:
                        if x.Name in (p['name'],p['caption']) and x.Value is not None: vals[p['name']]=str(x.Value)
                out[m.UniqueName]=vals
            cs.Close()
    cn.Close(); return out
def results(cub,hs,measures,where='',sub='',cube='Sales',depth=None,alls={}):
    """All places: list of (paths, values); paths: {h:[(name,caption),...]}; hs: [(hierarchy, levels, has all)]"""
    cn=connect(cub)
    sets=[]
    for h,n,a in hs: 
        if h in SETS: sets.append('{'+h+'}'); continue
        lv=','.join(f'{h}.Levels({i+(1 if a else 0)}).'+('AllMembers' if CALC[0] else 'Members') for i in range(n))
        sets.append('{'+(alls.get(h,h+'.Levels(0).Members')+',' if a else '')+lv+'}')
    ax='*'.join(sets) if sets else ''
    m='{'+','.join(measures)+'}'
    q=f'SELECT {m} ON 0'+(f', NON EMPTY {ax} ON 1' if ax else '')+f' FROM {sub or "["+cube+"]"} {where}'
    cs=w.Dispatch('ADOMD.Cellset'); cs.Open(q,cn)
    out=[]; cache={}
    for r in rows(cn,'members',cube): cache[r['MEMBER_UNIQUE_NAME']]=(r['MEMBER_CAPTION'],r['PARENT_UNIQUE_NAME'],r['LEVEL_NUMBER'])
    paths={}
    def path(mm,a):
        u=mm.UniqueName
        if u in paths: return paths[u]
        p=[]; x=u
        while x and x in cache and cache[x][2]>=(1 if a else 0): p.insert(0,(x,cache[x][0])); x=cache[x][1]
        paths[u]=p; return p
    if ax:
        P=cs.Axes(1).Positions
        for i in range(P.Count):
            M=P(i).Members; at={}
            j=-1
            for h,n,a in hs:
                j+=1
                if h in SETS:
                    k=SETS[h]; at[h]=[(M(j+x).UniqueName,M(j+x).Caption) for x in range(k)]; j+=k-1; continue
                p=path(M(j),a)
                if p: at[h]=p
            vals={}
            for k,me in enumerate(measures):
                v=cs(k,i).Value
                if v is not None: vals[me]=float(v)
            out.append((at,vals))
    else: out.append(({}, {me:float(cs(k).Value) for k,me in enumerate(measures) if cs(k).Value is not None}))
    cs.Close(); cn.Close()
    return out
