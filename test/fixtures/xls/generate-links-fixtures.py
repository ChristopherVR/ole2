"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-links-fixtures.py   (Windows, Excel, pywin32)
Writes a workbook with links to a second one, that second one after it changed, and what Excel
calculates before and after it updates the links with the second workbook closed.
"""
import json
import os
import sys
import shutil
import tempfile
import win32com.client

OUT = os.path.dirname(os.path.abspath(__file__))
P = "'[workbook-links-source.xls]Price list'!"
O = "'[workbook-links-source.xls]Other'!"
B = "'workbook-links-source.xls'!"
FORMULAS = [
    f"={P}A1", f"={P}A2*2", f"={P}C2", f'={P}C2&"|"', f"=SUM({P}A2:C3)", f"=SUM({P}A:A)", f"=COUNTA({P}A1:C6)",
    f"=COUNTBLANK({P}A1:C6)", f"=IF(FALSE,{P}D9,1)", f"=VLOOKUP(7,{P}A2:C6,2,FALSE)", f"=INDEX({P}A1:C6,3,2)",
    f"=MATCH(7,{P}A:A,0)", f"={P}B4", f"=SUM({B}Prices)", f"={B}Rate*4", f"={O}Local", f"={O}A1+1",
    f'=SUMIF({P}A2:A6,">2")', f'=COUNTIF({P}A2:A6,">2")', f"=ROWS({P}A2:C6)", f"=SUMPRODUCT({P}A2:A3*2)",
    f"=OFFSET({P}A2,1,2)", f"=ISBLANK({P}C2)", f"=AVERAGE({P}C1:C6)", f"={P}IV65536", f"=ISREF({P}A1)",
    f"=COLUMN({P}C2)", f"=ROW({P}C2)", f"=RANK(7,{P}A2:A6)", f"=SUBTOTAL(9,{P}A2:A6)", f"=SUBTOTAL(3,{P}A2:A6)",
    f"=LOOKUP(8,{P}A2:A6)", f"=COUNT({P}A1:C6)", f"=AREAS({P}A1:C6)", f"=LEN({P}B7)", f"={P}A1:A6", f"={P}A31:C31",
    f"=ISBLANK({P}Z9)", f"={P}A2:A3+1", f"=MAX({P}C1:C6,{O}A1)", f'=SUMIFS({P}C2:C6,{P}A2:A6,">2")', f"=LARGE({P}A2:A6,1)",
    f"=TYPE({P}A3)", f"=N({P}A3)", f"=T({P}B3)", f"=AND({P}A3,{P}A2)", f"=COLUMNS({P}A:C)", f"=MODE({P}A2:C6)",
    f"=NPV(0.1,{P}A2:A3)", f"=HLOOKUP(\"b\",{P}A1:C6,2,FALSE)", f"=PERCENTRANK({P}A2:A6,7)", f"=CONCATENATE({P}A1,{P}B1)",
    f"=SUM(({P}A2,{P}C3))", f"=TRANSPOSE({P}A1:A2)", f"=FREQUENCY({P}A2:A6,5)", f"=SUMPRODUCT(({P}A1:A6=\"a\")*1)", f"=STDEV({P}A2:A6)",
]


def text(cells):
    return [cell.Text for cell in cells]


def main():
    app = win32com.client.DispatchEx("Excel.Application")
    folder = tempfile.mkdtemp()
    try:
        app.DisplayAlerts = False
        app.AutomationSecurity = 3
        source = app.Workbooks.Add()
        source.CheckCompatibility = False
        source.Author = "ole2"
        sheet = source.Worksheets(1)
        sheet.Name = "Price list"
        sheet.Range("A1:C6").Value = (("a", "b", "c"), (1, 2.5, None), (True, "text", 4), (None, None, None), (3, "x" * 40, -1), (7, 8, 9))
        sheet.Range("B4").Formula = "=1/0"
        sheet.Range("B7").Value = "y" * 300
        other = source.Worksheets.Add(None, sheet)
        other.Name = "Other"
        other.Range("A1").Value = 11
        other.Range("B2").Value = "hi"
        source.Names.Add("Prices", "='Price list'!$A$2:$C$3")
        source.Names.Add("Rate", "=0.25")
        other.Names.Add("Local", "=Other!$B$2")
        path = os.path.join(folder, "workbook-links-source.xls")
        main_path = os.path.join(folder, "workbook-links.xls")
        source.SaveAs(path, 56)
        book = app.Workbooks.Add()
        book.CheckCompatibility = False
        book.Author = "ole2"
        cells = [book.Worksheets(1).Cells(i + 1, 1) for i in range(len(FORMULAS))]
        for cell, formula in zip(cells, FORMULAS):
            cell.Formula = formula
        book.SaveAs(main_path, 56)
        opened = text(cells)
        source.Close(False)
        app.CalculateFull()
        before = text(cells)
        book.Save()
        book.Close(False)

        source = app.Workbooks.Open(path)
        sheet = source.Worksheets("Price list")
        sheet.Range("A2").Value = 100
        sheet.Range("C2").Value = "new"
        sheet.Range("A5").Value = None
        sheet.Range("A4").Value = 5.5
        sheet.Range("D9").Value = 77
        source.Worksheets("Other").Range("B2:B3").Value = (("ho",), ("he",))
        source.Names("Prices").RefersTo = "='Price list'!$A$2:$C$3,'Price list'!$C$5" if "union" in sys.argv else "='Price list'!$A$5:$C$6"
        source.Save()
        source.Close(False)
        shutil.copy(main_path, os.path.join(OUT, "workbook-links.xls"))
        shutil.copy(path, os.path.join(OUT, "workbook-links-source.xls"))
        book = app.Workbooks.Open(main_path, 0)
        book.UpdateLink(path, 1)
        app.CalculateFull()
        cells = [book.Worksheets(1).Cells(i + 1, 1) for i in range(len(FORMULAS))]
        after = text(cells)
        full = [cells[0].Formula, cells[13].Formula, cells[15].Formula]
        book.SaveAs(os.path.join(tempfile.gettempdir() if len(sys.argv) < 2 else sys.argv[-1], "links-updated.xls"), 56)
        book.Close(False)
        full = [item.replace(folder, "C:\\data") for item in full]
        with open(os.path.join(OUT, "workbook-links.json"), "w", encoding="utf-8", newline="\n") as file:
            json.dump({"formulas": FORMULAS, "opened": opened, "before": before, "after": after, "paths": full}, file, indent=1)
            file.write("\n")
    finally:
        for item in list(app.Workbooks):
            item.Close(False)
        app.Quit()
        shutil.rmtree(folder, ignore_errors=True)


main()
