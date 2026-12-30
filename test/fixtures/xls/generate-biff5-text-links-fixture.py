"""Texts that show a cell, on a sheet and in a chart, saved as Excel 5.0/95 by Excel 16.

python generate-biff5-text-links-fixture.py

Only an Excel started here is used, and it is closed again.
"""
import os

import win32com.client

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "workbook-biff5-text-links.xls")
OWN, OTHER = "=Data!$E$2", "='My notes'!$B$2"

excel = win32com.client.DispatchEx("Excel.Application")
try:
    excel.DisplayAlerts = False
    excel.AutomationSecurity = 3
    book = excel.Workbooks.Add()
    book.CheckCompatibility = False
    sheet = book.Worksheets(1)
    sheet.Name = "Data"
    sheet.Range("A1:C4").Value = (("Cat", "One", "Two"), ("p", 1, 4), ("q", 2, 5), ("r", 3, 2))
    sheet.Range("E1:E2").Value = (("Main title",), ("box",))
    notes = book.Worksheets.Add(None, sheet)
    notes.Name = "My notes"
    notes.Range("B2").Value = "Other sheet"
    chart = sheet.ChartObjects().Add(10, 100, 300, 200).Chart
    chart.ChartType = 51
    chart.SetSourceData(sheet.Range("A1:C4"))
    chart.HasTitle = True
    chart.ChartTitle.Formula = "=Data!$E$1"
    for host in (sheet, chart):
        plain = host.Shapes.AddTextbox(1, 20, 20, 80, 30)
        plain.Name = "Plain"
        plain.TextFrame.Characters().Text = "Plain"
        for name, kind, left, top, formula in (("Own", None, 20, 60, OWN), ("Other", None, 20, 100, OTHER), ("Rectangle", 1, 120, 100, OTHER)):
            add = host.Shapes.AddTextbox if kind is None else host.Shapes.AddShape
            shape = add(kind or 1, left, top, 80, 30)
            shape.Name = name
            shape.DrawingObject.Formula = formula
    book.RemovePersonalInformation = True
    if os.path.exists(OUT):
        os.remove(OUT)
    book.SaveAs(OUT, 39)
    book.Close(False)
finally:
    excel.Quit()
