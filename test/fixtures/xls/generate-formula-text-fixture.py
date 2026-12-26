"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-formula-text-fixture.py   (Windows, Excel, pywin32)
Writes a workbook with formulas on cells, windows and another workbook, that other workbook, and what
Excel shows while it is open and closed. The files are made in a folder of the public user, because the
results name it; the folder is removed at the end.
"""
import json
import os
import shutil

import win32com.client

OUT = os.path.dirname(os.path.abspath(__file__))
FOLDER = os.path.join(os.environ['PUBLIC'], 'ole2-data')
NAME, OTHER = 'Text.xls', 'TextSource.xls'
# Where Excel 365 writes `@` in `FORMULATEXT`.
MARKS = [
    'A1:A3', 'A1:A3+1', '-A1:A3', 'A1', 'Nm', 'Nm+1', 'Nc', 'Nc+1', 'SUM(Nm)', 'SUM(Nm+1)', 'ABS(Nm)', 'INDEX(A1:A3,2)', 'INDEX(A1:A3,2)+1',
    'SUM(INDEX(A1:A3,2))', 'OFFSET(A1,1,1)', 'INDIRECT("A1")', 'INDIRECT("A1")&"x"', 'SUM(INDIRECT("A1:A3"))', 'IF(A1:A3,1,2)', 'IF(B1,A1:A3,2)',
    'IF(B1,A1,B2)', 'CHOOSE(B1,A1:A3,2)', 'CHOOSE(B1,A1,B2)', 'CHOOSE(A1:A3,1,2)', 'A1:B2 A2:C3', 'A1:INDEX(A1:A9,3)', 'SUM(A1:INDEX(A1:A9,3))',
    '(A1:A3)', '({1,2})', '{1,2}', '{1,2}+1', 'Nm:Nm', 'Sheet2!A1:A3', 'Sheet2!A1', 'Sheet1:Sheet2!A1', 'A:A', '1:1', 'A:A*2', 'CELL("row")',
    'CELL("row",A1:A3)', '1+CELL("row")', 'LEN(CELL("row"))', 'IF(CELL("row")=1,1,2)', 'SUM(A1:A3*B1:B3)', 'SUMPRODUCT(A1:A3*B1:B3)',
    'SUM((A1:A3>1)*1)', 'MAX(IF(A1:A3>1,A1:A3))', 'LOOKUP(2,1/(A1:A3>1),A1:A3)', 'MATCH(A1:A3,B1:B3,0)', 'MATCH(1,B1:B3*1,0)', 'AND(A1:A3>1)',
    'SUM(ABS(A1:A3))', 'ROW(A1:A3)', 'ROW()', 'ROW(A1:A3)+1', 'INDEX(A1:C3,0,1)', 'INDEX(A1:C3,ROW(A1:A3),1)', 'TRANSPOSE(A1:A3)',
    'MMULT(A1:B2,A1:B2)', 'VLOOKUP(A1:A3,A1:B3,2)', 'IFERROR(A1:A3,1)', 'IFERROR(INDEX(A1:A3,1),1)', 'A1:A3&"x"', 'A1:A3=B1:B3', 'NOT(A1:A3)',
    'RAND()', 'TODAY()', 'PI()', 'HYPERLINK(A1:A3)', 'GAMMA.DIST(A1:A3+1,B2,B3,B4)', 'SORTBY(A1:A3,B2)', 'ROMAN(B1)', 'SUM(FINV(A1:A3,B2,B3))',
    'REPLACE(A1:A3,B2,B3,B4)', 'VARP(A1:A3)', '1+SUM(B1)', 'SKEW(B1)', 'RANK.EQ(A1:A3,B2)', '1+GAMMA.INV(B1,B2,B3)', 'FORECAST.ETS({1,2},B2,B3)',
    'SUM(PMT(A1:A3,B2,B3))', '1+HARMEAN(B1)', 'GAUSS(B1)', 'SEQUENCE({1,2})', '1+REPT(B1,B2)', '1+AVERAGEA(B1)', 'MINVERSE(B1)',
    'CHISQ.TEST(B1,A1:A3)', 'NORM.S.INV(A1:A3)', 'TIMEVALUE(B1)', 'MDETERM(A1:A3)', 'DB(B1,B2,B3,A1:A3)', '1+NOT(B1)', 'TRANSPOSE(A1:A3+1)',
    'LEFT(A1:A3)', 'CEILING.PRECISE(A1:A3)', 'XOR(A1:A3)', 'VAR(A1:A3)', 'STDEVPA(A1:A3)', 'SECOND(A1:A3)', 'NORMINV(A1:A3+1,B2,B3)',
    'MIDB(A1:A3,B2,B3)', 'SUMPRODUCT({1,2})', 'SUM(NORM.S.DIST(A1:A3,B2))', 'MATCH({1,2},B2)', 'FINV({1,2},B2,B3)', '1+ROUNDDOWN(B1,B2)',
    'CUBEVALUE(A1:A3)', 'LOGNORMDIST(B1,B2,A1:A3)', '1+LARGE(B1,B2)', 'MID(B1,A1:A3,B3)', '1+REPLACEB(B1,B2,B3,B4)', 'ISERROR(A1:A3)',
    'STDEV.S(A1:A3+1)', 'DCOUNT(B1,A1:A3,B3)', 'AVERAGEA(B1)', 'SUM(MODE.MULT(A1:A3))', 'REPLACE(B1,B2,A1:A3,B4)', 'SUM(TAN(A1:A3))',
    'DB(B1,B2,B3,B4)', 'T.DIST({1,2},B2,B3)', 'TYPE(A1:A3)', '1+SWITCH(B1,B2,B3)', 'ISNA(A1:A3)', 'VLOOKUP(B1,B2,B3)', 'PHI(A1:A3)', 'SEARCHB(B1,B2)',
    'RIGHTB(B1)', 'PROB({1,2},B2,B3)', 'AVERAGE(A1:A3)', 'MIRR(A1:A3,B2,B3)', 'SUM(LEFT(A1:A3))', '1+COTH(B1)', 'DOLLAR(A1:A3+1)',
    '1+QUARTILE.EXC(B1,B2)', 'SUM(MIRR(A1:A3,B2,B3))', 'SUM(MUNIT(A1:A3))', 'PERCENTRANK.INC(A1:A3+1,B2)', 'COMBINA(A1:A3+1,B2)', 'SEARCHB(A1:A3,B2)',
    'SUM(NORM.INV(A1:A3,B2,B3))', 'SUM(LINEST(A1:A3))', 'CUBEMEMBER(A1:A3,B2)', 'ISLOGICAL({1,2})', 'SUM(CHOOSECOLS(A1:A3,B2))', 'DAY(A1:A3+1)',
    'RRI(B1,B2,B3)', 'CELL(B1)', 'IPMT(B1,B2,B3,B4)', 'SUM(FORECAST.ETS.CONFINT(A1:A3,B2,B3))', 'REPT(A1:A3,B2)', 'DCOUNT(B1,B2,B3)',
    'FISHERINV(A1:A3+1)', 'GAUSS({1,2})', 'FORECAST.ETS.STAT(B1,B2,A1:A3)', 'ISTEXT(A1:A3+1)', 'FISHER(A1:A3+1)', 'PDURATION(B1,A1:A3,B3)',
    '1+SIGN(B1)', 'CUBEMEMBERPROPERTY({1,2},B2,B3)', 'SYD(B1,B2,B3,A1:A3)', '1+XMATCH(B1,B2)', 'RANK.AVG({1,2},B2)', 'SUM(COUNTBLANK(A1:A3))',
    'ARABIC(A1:A3+1)', '1+XOR(B1)', 'IMSECH(A1:A3)', 'MATCH(B1,B2)', 'PERCENTILE(B1,A1:A3)', 'SUM(SEARCH(A1:A3,B2))', 'SECH(A1:A3+1)',
    'COUNTBLANK(A1:A3)', 'CHISQ.TEST(B1,B2)', 'ROUNDDOWN(A1:A3,B2)', 'CUBEMEMBERPROPERTY(B1,B2,A1:A3)', 'SEARCHB(A1:A3+1,B2)',
    'SUM(NUMBERVALUE(A1:A3))', 'FIXED(A1:A3)', 'FORECAST.ETS.CONFINT(A1:A3,B2,B3)', 'SUM(TTEST(A1:A3,B2,B3,B4))', 'COUNT(A1:A3)',
    'T.TEST(B1,B2,B3,A1:A3)', '1+TYPE(B1)', 'DBCS({1,2})', 'SUM(VDB(A1:A3,B2,B3,B4,B5))', 'SUM(F.TEST(A1:A3,B2))', 'FISHERINV({1,2})',
    'SUM(STEYX(A1:A3,B2))', '1+DATE(B1,B2,B3)', 'SUMX2MY2(A1:A3+1,B2)', 'TAKE(B1,A1:A3)', 'NEGBINOMDIST(B1,A1:A3,B3)', 'AREAS(B1)', 'Z.TEST({1,2},B2)',
    'DCOUNT(B1,B2,A1:A3)', 'SQRT(B1)', 'SUM(MAXA(A1:A3))', 'IMCSC(B1)', 'SUM(T.DIST.RT(A1:A3,B2))', '1+PERCENTRANK.EXC(B1,B2)', 'QUARTILE(A1:A3+1,B2)',
    'BETAINV({1,2},B2,B3)', 'SUM(IMSECH(A1:A3))', 'TEXT(A1:A3,B2)', 'T.DIST(A1:A3+1,B2,B3)', 'SORT(A1:A3+1)', 'ACOSH(B1)', 'YEAR(A1:A3)',
    'SUM(CUBERANKEDMEMBER(A1:A3,B2,B3))', 'SUM(ISO.CEILING(A1:A3))', 'NUMBERSTRING(A1:A3+1,B2)', 'DATEDIF(B1,B2,A1:A3)', 'RANDBETWEEN(A1:A3,B2)',
    'NORMINV(B1,A1:A3,B3)', '1+MMULT(B1,B2)', 'CRITBINOM(B1,A1:A3,B3)', 'LN(A1:A3+1)', 'OR({1,2})', '1+IPMT(B1,B2,B3,B4)', 'EXPONDIST(A1:A3+1,B2,B3)',
    'DDB({1,2},B2,B3,B4)', 'HLOOKUP(B1,B2,A1:A3)', 'FORECAST.ETS.STAT({1,2},B2,B3)', 'ISTEXT(B1)', 'SUM(MAX(A1:A3))', 'AND(A1:A3)',
    'DMAX(B1,B2,A1:A3)', 'CHISQ.INV.RT(B1,A1:A3)', 'ROUNDUP(B1,A1:A3)', 'SUM(VARA(A1:A3))', 'STANDARDIZE({1,2},B2,B3)', 'XMATCH(A1:A3,B2)',
    'SUM(NPV(A1:A3,B2))', 'SUM(TINV(A1:A3,B2))', 'NEGBINOMDIST(B1,B2,A1:A3)', 'SUBSTITUTE(A1:A3,B2,B3)', 'WEIBULL.DIST(B1,B2,B3,A1:A3)', 'IMCSCH(B1)',
    'SUM(CEILING(A1:A3,B2))',
]
CELLS = [
    'CELL("filename")', 'CELL("filename",A1)', 'CELL("filename",Sheet2!A1)', 'CELL("address")', 'CELL("address",B3:C4)', 'CELL("address",Sheet2!A1)',
    "CELL(\"address\",'My sheet'!B2:C3)", 'CELL("address",\u540d\u524d!A1)', 'CELL("contents")', 'CELL("row")', 'CELL("col")', 'CELL("type")', 'CELL("format")',
    'CELL("width")', 'CELL("protect")', 'CELL("prefix")', 'INFO("origin")', 'INFO("numfile")', 'INFO("release")',
]
Q = '[' + OTHER + ']Q!'
LINKS = [
    f'FORMULATEXT({Q}A1)', f'FORMULATEXT({Q}B1)', f'FORMULATEXT({Q}A3)', f'FORMULATEXT({Q}A7)', f'FORMULATEXT({Q}A8)', f'ISFORMULA({Q}A1)', f'ISFORMULA({Q}B1)', f'CELL("address",{Q}A1)',
    f'CELL("contents",{Q}A1)', f'CELL("contents",{Q}A6)', f'CELL("filename",{Q}A1)', f'CELL("format",{Q}B1)', f'CELL("row",{Q}B4)', f'CELL("col",{Q}B4)', f'CELL("type",{Q}A2)',
    f'CELL("width",{Q}A2)', f'CELL("width",{Q}D2)', f'CELL("prefix",{Q}A2)', f'CELL("protect",{Q}A2)', f'CELL("protect",{Q}B1)', f'CELL("color",{Q}B2)', f'CELL("parentheses",{Q}B2)',
    f'SHEET({Q}A1)', f'SHEETS({Q}A1)', f'{Q}A1', f'SUM({Q}A1:B2)', f'ROW({Q}B4)', f'AREAS({Q}B4)', f'{OTHER}!Rate', f"'[{OTHER}]My sheet'!A1", f'[{OTHER}]\u540d\u524d!A1',
]


def name_sheets(book, names):
    while book.Worksheets.Count < len(names):
        book.Worksheets.Add()
    for index in range(len(names)):
        book.Worksheets(index + 1).Name = f'x{index}'
    for index, name in enumerate(names):
        book.Worksheets(index + 1).Name = name


def main():
    app = win32com.client.DispatchEx('Excel.Application')
    os.makedirs(FOLDER)
    try:
        app.DisplayAlerts = False
        app.AutomationSecurity = 3
        other = app.Workbooks.Add()
        other.CheckCompatibility = False
        other.Author = 'ole2'
        name_sheets(other, ['Q', 'My sheet', '\u540d\u524d'])
        q = other.Worksheets(1)
        q.Range('A1').Formula = '=B1*2'
        q.Range('B1').Value = 3
        q.Range('B1').NumberFormat = '0.00'
        q.Range('B1').Locked = False
        q.Range('B2').Value = -4
        q.Range('B2').NumberFormat = '0_);[Red](0)'
        q.Range('A2').Value = 'txt'
        q.Range('A2').HorizontalAlignment = -4108
        q.Range('A3').FormulaArray = '=B1*3'
        q.Range('A7').Formula = '=IF(Q!B1>2,"a",ROUND(B1,1))&SUM(B1:B2,4)'
        q.Range('A8').Formula = "='My sheet'!A1"
        q.Range('D1').ColumnWidth = 14
        other.Worksheets(2).Range('A1').Value = 5
        other.Worksheets(3).Range('A1').Value = 6
        other.Names.Add('Rate', '=Q!$B$1')
        other.SaveAs(os.path.join(FOLDER, OTHER), 56)

        book = app.Workbooks.Add()
        book.CheckCompatibility = False
        book.Author = 'ole2'
        name_sheets(book, ['Sheet1', 'Sheet2', 'My sheet', '\u540d\u524d'])
        chart = book.Charts.Add()
        chart.Name = 'Chart'
        for name, target in (('Nm', '=Sheet1!$A$1:$A$3'), ('Nc', '=Sheet1!$A$1')):
            book.Names.Add(name, target)
        s = book.Worksheets('Sheet1')
        s.Activate()
        s.Range('B1:B2').Value = ((1,), (2,))
        s.Range('A1:A3').Value = ((1,), (2,), (3,))
        app.Calculation = -4135
        for column, formulas in ((6, MARKS), (8, CELLS), (10, LINKS)):
            for index, formula in enumerate(formulas):
                s.Cells(index + 5, column).Formula = '=' + formula
        s.Range(s.Cells(5, 7), s.Cells(4 + len(MARKS), 7)).Formula = '=FORMULATEXT(F5)'
        s.Range(s.Cells(5, 11), s.Cells(4 + len(LINKS), 11)).Formula = '=FORMULATEXT(J5)'
        s.Range('B2:C9').Select()
        s.Range('C3').Activate()
        s.Range('C3').Value = 12.5
        s.Range('C3').NumberFormat = '#,##0.0'
        app.ActiveWindow.ScrollRow = 2
        app.ActiveWindow.ScrollColumn = 2
        app.Calculation = -4105
        app.CalculateFull()

        def links():
            return [[v if isinstance(v, bool) or not isinstance(v, int) else {'error': '#N/A'} for v in row] for row in s.Range(s.Cells(5, 10), s.Cells(4 + len(LINKS), 11)).Value]

        book.SaveAs(os.path.join(FOLDER, NAME), 56)
        app.CalculateFull()
        opened = links()
        other.Close(False)
        app.CalculateFull()
        closed = links()
        book.Save()
        book.Close(False)
        # Text of formulas can change when the file is opened again.
        book = app.Workbooks.Open(os.path.join(FOLDER, NAME), 0)
        s = book.Worksheets('Sheet1')
        app.CalculateFull()
        assert links() == closed
        book.Save()
        book.Close(False)
        shutil.copy(os.path.join(FOLDER, NAME), os.path.join(OUT, 'workbook-formula-text.xls'))
        shutil.copy(os.path.join(FOLDER, OTHER), os.path.join(OUT, 'workbook-formula-text-source.xls'))
        with open(os.path.join(OUT, 'workbook-formula-text.json'), 'w', encoding='utf-8', newline='\n') as file:
            json.dump({'folder': FOLDER + '\\', 'opened': opened, 'closed': closed}, file, ensure_ascii=False, indent=1)
            file.write('\n')
    finally:
        for item in list(app.Workbooks):
            item.Close(False)
        app.Quit()
        shutil.rmtree(FOLDER, ignore_errors=True)


main()
