"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-iterations-fixture.py   (Windows, Excel, pywin32)
Asks Excel for functions that it calculates with its own iterations and approximations, with
random arguments. No workbook is saved.
"""
import json
import os
import random
import win32com.client

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "workbook-iterations.json")
ERRORS = {-2146826252: "#NUM!", -2146826281: "#DIV/0!", -2146826273: "#VALUE!"}


def array(values):
    return "{" + ",".join(map(repr, values)) + "}"


def formulas():
    random.seed(20261226)
    pick, uniform, whole = random.choice, random.uniform, random.randint
    chance = lambda: round(pick([uniform(0.01, 0.99), uniform(0.0001, 0.01), uniform(0.99, 0.9999)]), 4)
    for _ in range(80):
        n, pv, rate = pick([3, 7.5, 10, 24, 60, 120, 360]), pick([250, 1000, 50000]), uniform(-0.02, 0.2)
        payment = round(-pv * rate / (1 - (1 + rate) ** -n), 2)
        yield f"RATE({n},{payment},{pv},{pick([0, 0, round(uniform(-0.6, 0.6) * pv, 2)])},{whole(0, 1)},{pick([0.1, 0.1, 0.05, 0.01])})"
    for _ in range(60):
        k = whole(2, 11)
        flows = [-round(uniform(1000, 2000), 2)] + [round(uniform(0.1, 2.4) * 1400 / k, 2) for _ in range(k)]
        yield f"IRR({array(flows)},{pick([0.1, 0.1, 0.05, 0.2])})"
    for _ in range(80):
        k = whole(1, 12)
        flows = [-1000] + [round(uniform(10, 2600) / k, 2) for _ in range(k)]
        days = [40000]
        for _ in range(k):
            days.append(days[-1] + whole(5, 500))
        yield f"XIRR({array(flows)},{array(days)},{pick([0.1, 0.1, 0.3, 0.01, 0, -0.1, 1])})"
    for _ in range(80):
        settle = whole(40000, 41000)
        yield (
            f"YIELD({settle},{settle + whole(200, 8000)},{round(uniform(0, 0.12), 4)},{round(uniform(60, 140), 3)},"
            f"{pick([100, 100, 105])},{pick([1, 2, 4])},{whole(0, 4)})"
        )
    for name in "JYIK":
        for order in (0, 1, 2, 5, 12, 30):
            for x in (0.02, 1.99, 2, 3.75, 7.99, 8, 40, 300, round(uniform(0.1, 8), 3), round(uniform(8, 60), 3)):
                yield f"BESSEL{name}({x},{order})"
    for _ in range(6):
        a, b, c = round(uniform(0.3, 12), 2), round(uniform(0.3, 12), 2), whole(1, 60)
        yield from (
            f"NORMSINV({chance()})", f"NORMINV({chance()},{a},{b})", f"LOGINV({chance()},{a / 10},{b / 10})",
            f"GAMMAINV({chance()},{a},{b})", f"CHIINV({chance()},{c})", f"CHISQ.INV({chance()},{c})",
            f"TINV({chance()},{c})", f"T.INV({chance()},{c})", f"FINV({chance()},{c},{whole(1, 40)})",
            f"F.INV({chance()},{c},{whole(1, 40)})", f"BETAINV({chance()},{a},{b})",
        )


def restarts():
    """Flows and payments with which the first steps lead nowhere, or to a rate that is none."""
    random.seed(20261229)
    pick, uniform, whole = random.choice, random.uniform, random.randint
    yield "IRR({-1766.3,31.76,-17.61,101.54,30.2,214.85,44.34,126.65,83.04,113.46,79.38,-106.51,-55.56})"
    for i in range(140):
        flows = [round(uniform(-1500, 1500), 2) for _ in range(whole(3, 9))]
        if i % 9 == 0:
            flows = [0] + flows
        yield f"IRR({array(flows)},{pick([0.1, 0.1, 0.05, 0.2, 0.5, -0.1, 1])})"
    for _ in range(80):
        n, pv = pick([10, 24, 60, 120, 360]), pick([250, 1000, 50000])
        payment = round(pv * uniform(0.02, 0.25), 2)
        yield f"RATE({n},{-payment},{pv},{pick([0, round(uniform(-0.6, 0.6) * pv, 2)])},{whole(0, 1)},{pick([0.1, 0.2, 0.5, 0.001])})"
    for _ in range(40):
        yield f"XIRR({{-1000,{pick([0.01, 0.1, 1, 12.28, 60])}}},{{40000,{40000 + whole(5, 300)}}},{pick([0.1, 0.3, -0.1, 0])})"


def main():
    app = win32com.client.DispatchEx("Excel.Application")
    try:
        app.DisplayAlerts = False
        app.AutomationSecurity = 3
        asked = list(formulas())
        first = len(asked)
        asked += restarts()
        sheet = app.Workbooks.Add().Worksheets(1)
        cells = sheet.Range(sheet.Cells(1, 1), sheet.Cells(len(asked), 1))
        cells.Formula = [("=" + formula,) for formula in asked]
        found = [ERRORS.get(row[0], row[0]) for row in cells.Value2]
        version = f"Microsoft Excel {app.Version}.{app.Build}"
    finally:
        for book in list(app.Workbooks):
            book.Close(False)
        app.Quit()
    with open(OUT, "w", encoding="utf8", newline="\n") as file:
        lines = ["    " + json.dumps(pair) for pair in zip(asked, found)]
        file.write('{\n  "producer": ' + json.dumps(version) + ',\n  "formulas": [\n' + ",\n".join(lines[:first]))
        file.write('\n  ],\n  "restarts": [\n' + ",\n".join(lines[first:]) + "\n  ]\n}\n")


main()
