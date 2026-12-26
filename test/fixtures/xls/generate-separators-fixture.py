"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-separators-fixture.py   (Windows, Excel, pywin32)
Records what formulas return under other decimal and thousands separators, which are settings of Excel, not
of Windows; they are put back at the end. Dates in text follow the settings of Windows, which were those of
the United States with the short date `yyyy-MM-dd`.
"""
import json
import os
import random

import win32com.client

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'workbook-separators.json')
SETS = [(',', '.'), ('.', '\u2019'), ('.', ' '), (',', "'"), (';', '.'), ('.', ',')]
N=[0,1.5,-1234.5,1234567.891,0.000123456,-0.5,1e20,1.5e-10,12345678901,1e21]
F=[]
for n in N:
    F+=[f'FIXED({n!r},2)',f'FIXED({n!r},3,TRUE)',f'FIXED({n!r},-2)',f'DOLLAR({n!r},2)',f'DOLLAR({n!r},0)',f'"x"&{n!r}',f'VALUETOTEXT({n!r})',f'TEXT({n!r},"#SP##0DP00")',f'TEXT({n!r},"0DP0")',f'TEXT({n!r},"#,##0.00")',f'TEXT({n!r},"0.0")',f'TEXT({n!r},"0DP0E+00")',f'TEXT({n!r},"General")',f'TEXT({n!r},"0DP00%")',f'TEXT({n!r},"#SP##0SPDP0")',f'TEXT({n!r},"# ?/?")',f'LEN({n!r})',f'COMPLEX({n!r},2.5)',f'ROMAN(3)&{n!r}']
T=['1DP5','1SP234DP5','1SP234','12SP34','1SP23','1SP234SP567','1SP2345','SP123','1SPSP234','-1DP5','(1DP5)','$1DP50','$1SP234DP50','-$1DP5','($2DP5)','1DP5%','1DP5E3','1DP5e-2','1 1/2','1.5','1,5','1,234.5','1,234','1.234','1.2.2020','1/2/2020','2020-01-02','1DP','DP5','DP','1:30','1:30DP5','1:30:15DP25','0:0:1.5','1DP5 ',' 1DP5','1 DP5','1 234','1.234,5','+1DP5','1DP5-','1DP5$','5 Jan','Jan 5, 2020','1SP234DP5%','1 234,5','1-2','1DP2DP3','1SP234E2',"1'234.5",'10SP000SP000DP25']
for t in T:
    F+=[f'VALUE("{t}")',f'"{t}"+0',f'NUMBERVALUE("{t}")',f'ISNUMBER(--"{t}")',f'IMREAL("{t}+2i")',f'COUNTIF($A$1:$A$8,"{t}")',f'COUNTIF($A$1:$A$8,">{t}")',f'SUM("{t}",1)',f'FIXED("{t}",1)',f'DATEVALUE("{t}")',f'TIMEVALUE("{t}")']
F+=['ARRAYTOTEXT({1.5,2;"a",TRUE})','ARRAYTOTEXT({1.5,2;"a",TRUE},1)','ARRAYTOTEXT({1.5;2})','TEXTJOIN(";",TRUE,1.5,2.25)','CONCATENATE(1.5,"|",-2.5)','IMSUM("1DP5+2i","1+1DP5i")','IMPRODUCT("1DP5+2i",2)','IMABS("3+4DP5i")','IMSQRT("2DP5")','T(1.5)','SUBSTITUTE(1.5,"DP","_")','FIND("DP",1.5)','CELL("format",A1)','LEFT(1234.5,5)','REPT(1.5,2)','EXACT(1.5,"1DP5")','1.5="1DP5"','TEXT(43831.5,"h:mm:ss.00")','TEXT(43831.5123,"h:mm:ssDP00")','TEXT(43831.5123,"ssDP0")','TEXT(43831,"m/d/yyyy")','TEXT(43831,"d.m.yyyy")','TEXT(1234567,"0SP")','TEXT(1234567,"0DP0SP")','TEXT(1234567,"0,")','TEXT(1.5,"0\\DP0")','TEXT(1.5,"[<2]0DP0;0")','TEXT(1.5,"[<1DP7]0DP00;0")','TEXT(1.5,"[<1.7]0DP00;0")','DOLLARFR(1.125,16)','BASE(7,2)','TEXT(1.5,"0DP0""a""")','TEXT("1DP5","0DP00")','TEXT("1.5","0DP00")','VALUE("1DP5")*2','SUMIF($A$1:$A$8,"<1DP5")','SUMPRODUCT(--("1DP5"=$A$1:$A$8&""))','MATCH("1DP*",$B$1:$B$3,0)','RATE(10,-100,"800DP5")','WEEKDAY("1/2/2020")','UPPER(1.5)','ENCODEURL(1.5)','UNICODE("DP")','SEARCH("DP",1234.5)','VLOOKUP("1DP5",$B$1:$B$3,1,FALSE)']
P=['1DP5','1SP234','1SP234DP5','12SP34','(1DP5)','$1DP50','($2)','-$3','5%','1DP5E3','1E2','1e-2','1 1/2','1:30','5 Jan','2020-01-02','1DP','DP5','+2','-2','1DP5-','--2','+-2','2 ','1 2','TRUE','0','1/2','3 1/4','2020-01-02 1:30','1E400','DP','a','- 2','+ 2','1E','E2','%5','$','-1SP234%','(-1)','1E+2','1E 2']
J=[]
for p in P:
    J+=[p,p+'i',p+'+2i',p+'-DP5j','3+'+p+'i','3-'+p+'i','3'+p+'i',p+' + 2i',p+'+i',p+'-i',p+'i+1','+'+p+'i']
J+=['i','-i','+i','j','I','J','1I','2i ',' 2i','2 i','1+2','1+2+3i','1-2-3i','1+2i3','i2','1+i2','','  ','1+ i','1 +i','1 + i','1+-i','1--i','1E2i','1E+2i','1E-2+3E-1i','1E2+1E2i','2ij','1+2ii','1e2e3i','1i+2i','5 - 3 i','1 - 2 j']
G=[]
for j in dict.fromkeys(J): G+=[f'IMREAL("{j}")',f'IMAGINARY("{j}")',f'IMSUM("{j}",0)']
T=['1/2/2020','1-2-2020','1.2.2020','2020/1/2','2020-1-2','01/02/20','1/2/20','13/2/2020','2/13/2020','20/1/2','20/13/2','1/2','13/2','2/13','1/2020','2020/1','5 Jan 2020','Jan 5 2020','5-Jan-20','1 2 2020','010220','01022020','20200102','200102','1/2/2020 1:30','1/2/99','1/2/29','1/2/30','31/4/2020','29/2/2019','2/29/2020','0/1/2020','1/0/2020','1/2/1899','1/2/1900','1/2/9999','1/2/10000','1/2-2020','1.2','12/11/10','30/12/11','99/12/11','1/2/2020 1:30 PM','Jan 2020','2020 Jan 5','1/1/1','32/1/1','5/2020/1','1/2/020','11/12/13 5:00','1,2,2020','Feb/3/2020','3/Feb/2020']
T+=['1-2','2020-13-1','20-1-2','20-1-32','1-1-20','31-1-2','99-12-31','00-1-2','29-1-2','30-1-2','2020/1-2','2020-1/2','1-2-3','45-1-1','2-13','13-2','13-1','1-13','0-1-2','2020-2-30','20-2-30','2020- 1-2','2020 1 2','5-1','1-32','32-1','1-1900','1900-1','2020-1-2 1:30','20-1-2 1:30','5 Jan','Jan 5','Jan-5','5-Jan','Jan-20','Jan 32','20-Jan-5','2020-Jan-5','Jan-5-2020','5 January 20','January 5, 2020','20 January 5','100-1-2','12-31','31-12','1/2/3 1:30','5-Jan 1:30']
ERRORS = {-2146826252: '#NUM!', -2146826281: '#DIV/0!', -2146826273: '#VALUE!', -2146826246: '#N/A', -2146826259: '#NAME?'}
plain = lambda v: {'error': ERRORS[v]} if isinstance(v, int) and v in ERRORS else v
R = random.Random(3)
app = win32com.client.DispatchEx('Excel.Application')
old = (app.UseSystemSeparators, app.DecimalSeparator, app.ThousandsSeparator)
try:
    s = app.Workbooks.Add().Worksheets(1)
    s.Range('A1:A8').Value = tuple((v,) for v in (1.5, 1234.5, 0, -2.5, 15, 1.23, 100, 43831))
    s.Range('B1:B3').Formula = tuple((f'="{v}"',) for v in ('1.5', '1,5', '1.234'))
    def ask(formulas):
        r = s.Range(f'D1:D{len(formulas)}')
        r.Formula2 = tuple(('=' + f,) for f in formulas)
        app.Calculate()
        return [[f, plain(v[0])] for f, v in zip(formulas, r.Value2)]
    out = {'separators': {}}
    for point, comma in SETS:
        app.DecimalSeparator, app.ThousandsSeparator, app.UseSystemSeparators = point, comma, False
        fill = lambda f: f.replace('DP', point).replace('SP', comma)
        pairs = ask([fill(f) for f in F if not (comma == ' ' and '?/?' in f)])
        pairs = R.sample(pairs, 150)
        if comma not in " '" and point != ';': pairs += R.sample([p for p in ask([fill(f) for f in G]) if not any(x in p[0] for x in ('31/2i', '1:30-i', '3ai'))], 90)
        out['separators'][point + comma] = pairs
    app.UseSystemSeparators = True
    out['dates'] = [[t, v if isinstance(v, float) else None] for t, (_, v) in zip(T, ask([f'DATEVALUE("{t}")' for t in T]))]
finally:
    app.DecimalSeparator, app.ThousandsSeparator, app.UseSystemSeparators = old[1], old[2], old[0]
    app.DisplayAlerts = False
    app.Quit()
open(OUT, 'w', encoding='utf8', newline='\n').write(json.dumps(out, ensure_ascii=False, separators=(',', ':')) + '\n')
