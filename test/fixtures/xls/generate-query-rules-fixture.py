"""Conditional formats and validations around query tables that get more or fewer rows, in Excel 16.

python generate-query-rules-fixture.py

workbook-query-rules-before.xls has a query table at B2 on every sheet, with rules on it.
workbook-query-rules-after.xls is the same workbook after Excel refreshed each query. The name of
a sheet says how many rows the query had and got. Only an Excel started here is used, and it is
closed again.
"""
import os
import tempfile

import win32com.client

OUT = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(tempfile.mkdtemp(), "items.csv")
ONE, TWO = "=$Z$1>1", "=$Z$2>1"
# Rows before and after, refresh style (1 inserts cells, 2 rows), rules and validations.
SHEETS = [
    (4, 6, 1, [("B2:C12", "=B1>1")], []),
    (4, 6, 1, [("B3:C6", "=$B3<>$B2")], []),
    (4, 7, 1, [("B4:B5", "=B6>1"), ("C3:C6", "=C3>C5")], []),
    (6, 3, 1, [("B4:C5", "=$B4<>$B3"), ("B8:C8", TWO)], []),
    (6, 3, 1, [("B2:C12", "=$B2=$C4")], []),
    (8, 10, 1, [("B6", ONE)], []),
    (8, 10, 1, [("B5", ONE), ("C3:C5", TWO)], []),
    (8, 11, 1, [("B4:B5,B8", ONE)], []),
    (4, 7, 1, [("B2,B4", ONE), ("B3,B5", TWO)], []),
    (6, 9, 2, [("B2:C8", "=$B2>$B1")], [("B3:B8", ONE)]),
    (6, 9, 1, [("C4:C7", "=B7>1"), ("D3:D9", "=C8>1")], [("D3:D9", "=C8>1")]),
    (7, 9, 1, [("B2:C9", ONE), ("B6:C8", TWO)], []),
    (6, 7, 1, [("A3:D8", "=$B3<>$B2")], []),
    (6, 4, 1, [("B3:C8", "=$B3<>$B2"), ("C7:C8", TWO)], [("B4:B9", "=B4>B3")]),
]


def fill(count):
    with open(DATA, "w") as file:
        file.write("H1,H2\n" + "".join(f"{i * 10 + 1},{i * 10 + 2}\n" for i in range(1, count + 1)))


def save(book, name):
    for sheet in book.Worksheets:
        sheet.QueryTables(1).Connection = r"TEXT;C:\Data\items.csv"
    book.BuiltinDocumentProperties("Author").Value = "Fixture Author"
    book.RemovePersonalInformation = True
    book.SaveAs(os.path.join(OUT, name), 56)
    book.Close(False)


def main():
    app = win32com.client.DispatchEx("Excel.Application")
    try:
        app.DisplayAlerts = False
        book = app.Workbooks.Add()
        book.CheckCompatibility = False
        while book.Worksheets.Count < len(SHEETS):
            book.Worksheets.Add(None, book.Worksheets(book.Worksheets.Count))
        for number, (before, after, style, formats, validations) in enumerate(SHEETS, 1):
            sheet = book.Worksheets(number)
            sheet.Name = f"{number} {before} to {after}"
            sheet.Activate()
            fill(before)
            query = sheet.QueryTables.Add("TEXT;" + DATA, sheet.Range("$B$2"))
            query.TextFileCommaDelimiter = True
            query.TextFilePromptOnRefresh = False
            query.RefreshStyle = style
            query.AdjustColumnWidth = False
            query.Refresh(False)
            for cells, formula in formats:
                sheet.Range(cells).Cells(1, 1).Select()
                sheet.Range(cells).FormatConditions.Add(2, None, formula).Interior.ColorIndex = 6
            for cells, formula in validations:
                sheet.Range(cells).Cells(1, 1).Select()
                sheet.Range(cells).Validation.Add(7, 1, 1, formula)
        # The neutral path loses the settings of the text file, so the refresh starts from a copy.
        copy = os.path.join(os.path.dirname(DATA), "copy.xls")
        book.SaveAs(copy, 56)
        save(book, "workbook-query-rules-before.xls")
        book = app.Workbooks.Open(copy, 0)
        book.CheckCompatibility = False
        for number, (_, after, *_rest) in enumerate(SHEETS, 1):
            fill(after)
            book.Worksheets(number).Activate()
            book.Worksheets(number).QueryTables(1).Refresh(False)
        save(book, "workbook-query-rules-after.xls")
        os.remove(copy)
    finally:
        app.Quit()
    os.remove(DATA)
    os.rmdir(os.path.dirname(DATA))


main()
