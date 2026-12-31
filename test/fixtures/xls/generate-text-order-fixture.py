"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-text-order-fixture.py   (Windows, Excel, pywin32)
Asks a new Excel to compare random short texts with hyphens, apostrophes, symbols and accents, and for the order of the
items of a pivot table over such texts. No workbook is saved.
"""
import json
import os
import random
import win32com.client

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "workbook-text-order.json")
SYMBOLS = " !\"#$%&()*,./:;?@[\\]^_`{|}~\u00a1\u00a6\u00a8\u00af\u00b4\u00b8\u00bf\u02dc\u2018\u2019\u201a\u201c\u201d\u201e\u2039\u203a\u00a2\u00a3\u00a4\u00a5\u20ac+<=>\u00b1\u00ab\u00bb\u00d7\u00f7\u00a7\u00a9\u00ac\u00ae\u00b0\u00b5\u00b6\u00b7\u2026\u2020\u2021\u2022\u2030"
MARKS = "-'\u2013\u2014\u00ad"
LETTERS = {"a": "a\u00e1\u00e0\u00e2\u00e4\u00e3\u00e5\u0103\u0105\u00aa", "e": "e\u00e9\u00e8\u00ea\u00eb\u011b\u0119", "o": "o\u00f3\u00f2\u00f4\u00f6\u00f5\u00f8\u0151\u00ba", "n": "n\u00f1\u0144\u0148", "s": "s\u0161\u015b\u015f\u00df", "2": "2\u00b2\u00bd"}


def texts():
    random.seed(20270104)
    pick, whole = random.choice, random.randint
    for i in range(700):
        word = [pick("aeons2b1") for _ in range(whole(1, 4))]

        def write():
            parts = []
            for c in word:
                c = pick(LETTERS[c]) if i % 3 == 0 and c in LETTERS else c
                parts.append(c.upper() if whole(0, 4) == 0 and len(c.upper()) == 1 else c)
                parts.append(pick(MARKS) if whole(0, 3) == 0 else pick(SYMBOLS) if i % 3 == 1 and whole(0, 2) == 0 else "")
            return "".join(parts)

        yield write(), write()


def main():
    pairs = list(texts())
    items = {}
    for text, _ in pairs:
        if text.strip() == text and text[0] not in MARKS + SYMBOLS + "\u00bd" and any(c in "aeonsb" for c in text) and "\u00ad" not in text:
            items.setdefault(text.lower(), text)
    items = list(items.values())[:160]
    app = win32com.client.DispatchEx("Excel.Application")
    try:
        app.DisplayAlerts = False
        book = app.Workbooks.Add()
        sheet = book.Worksheets(1)
        quoted = [tuple('"' + text.replace('"', '""') + '"' for text in pair) for pair in pairs]
        target = sheet.Range(f"A1:A{len(pairs)}")
        target.Formula = [(f"=IF({a}<{b},-1,IF({a}={b},0,1))",) for a, b in quoted]
        orders = [int(row[0]) for row in target.Value2]
        source = sheet.Range(f"C1:D{len(items) + 1}")
        source.Value2 = [("Item", "Units")] + [("'" + text, 1) for text in items]
        table = book.PivotCaches().Create(1, source).CreatePivotTable(sheet.Range("F3"), "Order")
        field = table.PivotFields("Item")
        field.Orientation = 1
        table.AddDataField(table.PivotFields("Units"), "Sum", -4157)
        shown = [str(row[0]) for row in field.DataRange.Value2]
        book.Close(False)
    finally:
        app.Quit()
    with open(OUT, "w", encoding="utf-8", newline="\n") as file:
        rows = ",\n".join(json.dumps([a, b, order]) for (a, b), order in zip(pairs, orders))
        file.write('{"pairs": [\n' + rows + '\n],\n"items": ' + json.dumps(items) + ',\n"sorted": ' + json.dumps(shown) + "}\n")


if __name__ == "__main__":
    main()
