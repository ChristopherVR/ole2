"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-smoothing-fixture.py   (Windows, Excel, pywin32)
Asks Excel for forecasts by exponential smoothing of short random series. No workbook is saved.
"""
import datetime
import json
import os
import random
import win32com.client

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "workbook-smoothing.json")
ERRORS = {-2146826252: "#NUM!", -2146826281: "#DIV/0!", -2146826273: "#VALUE!", -2146826246: "#N/A"}


def formulas():
    random.seed(20261227)
    pick, uniform, gauss = random.choice, random.uniform, random.gauss
    for i in range(200):
        n = 2 + i % 9
        scale = pick([1, 1, 100, 0.01, 30000])
        level, slope, bend, noise = uniform(-10, 40), uniform(-3, 3), pick([0, 0, 0.1, 1, 3]), pick([0.1, 1, 4])
        values = []
        for _ in range(n):
            values.append(round((level + gauss(0, noise)) * scale, pick([0, 2, 3])))
            level += slope
            slope += gauss(0, bend)
        first, step = pick([1, 1, 2015, 45292, 0.5]), pick([1, 1, 7, 0.25])
        times = [first + k * step for k in range(n)]
        points = list(zip(values, times))
        if i % 5 == 0:
            random.shuffle(points)
        a = "{" + ";".join(repr(v) for v, _ in points) + "}"
        t = "{" + ";".join(repr(v) for _, v in points) + "}"
        season = pick([",0", ",0", ",1", ""]) if n <= 4 else ",0"
        for ahead in (1, 3, pick([0, 2, 2.5, 40])):
            yield f"FORECAST.ETS({times[-1] + ahead * step},{a},{t}{season})"
        for kind in range(1, 9):
            yield f"FORECAST.ETS.STAT({a},{t},{kind}{season})"
        for ahead in (1, 4):
            yield f"FORECAST.ETS.CONFINT({times[-1] + ahead * step},{a},{t},{pick([0.95, 0.8, 0.99])}{season})"
        if n <= 4:
            yield f"FORECAST.ETS.SEASONALITY({a},{t})"
    y, t = "{10;12;11;15;18}", "{1;2;3;4;5}"
    yield from (
        f"FORECAST.ETS(9,{y},{{1;2;3}},0)", f"FORECAST.ETS(9,{y},{{1;1;1;1;1}},0)", "FORECAST.ETS(9,{5},{1},0)",
        f"FORECAST.ETS.STAT({y},{t},0,0)", f"FORECAST.ETS.STAT({y},{t},9,0)", f"FORECAST.ETS.CONFINT(5,{y},{t},0.95,0)",
        f"FORECAST.ETS.CONFINT(6,{y},{t},1,0)", f"FORECAST.ETS.CONFINT(6,{y},{t},0,0)", f"FORECAST.ETS.CONFINT(6,{y},{t},,0)",
        "FORECAST.ETS(6,{5;5;5;5;5},{1;2;3;4;5},0)", "FORECAST.ETS(12,{5;7;9;11;13;15;17;19},{1;2;3;4;5;6;7;8},0)",
    )


def literal(values):
    return "{" + ";".join(repr(value) for value in values) + "}"


def longer():
    """Longer series: seasons, dates, gaps, times that repeat, any order."""
    random.seed(20261228)
    pick, uniform, gauss = random.choice, random.uniform, random.gauss
    for i in range(110):
        period = pick([0, 0, 2, 3, 4, 5, 6, 7, 12])
        n = random.randint(7, 36) if not period else random.randint(period + 2, min(5 * period + 4, 48))
        level, slope, noise = uniform(-10, 40), uniform(-2, 2), pick([0.1, 1, 4])
        season = [gauss(0, pick([1, 5])) for _ in range(max(period, 1))]
        values = [round(level + k * slope + gauss(0, noise) + (season[k % period] if period else 0), 1) for k in range(n)]
        kind = pick(["step", "step", "month", "end", "quarter", "year", "week"])
        if kind in ("step", "week"):
            first, step = pick([(1, 1), (2015, 0.25), (3, 2)]) if kind == "step" else (45292, 7)
            times = [first + k * step for k in range(n)]
        else:
            months, year, times = {"month": 1, "end": 1, "quarter": 3, "year": 12}[kind], pick([2013, 2019]), []
            for k in range(n):
                at = k * months + (kind == "end")
                day = datetime.date(year + at // 12, at % 12 + 1, 1) - datetime.timedelta(kind == "end")
                times.append((day - datetime.date(1899, 12, 30)).days)
        points = list(zip(times, values))
        if i % 4 == 0:
            for _ in range(random.randint(1, max(1, n // 5))):
                points.pop(random.randrange(1, len(points) - 1))
        if i % 7 == 0:
            points += [(at, round(value + 1.5, 1)) for at, value in random.sample(points, 2)]
        if i % 5 == 0:
            random.shuffle(points)
        t, a = (literal([point[side] for point in points]) for side in (0, 1))
        tail = f",{pick([period, 1, 1, 0])},{pick([1, 1, 0])},{pick([1, 1, 2, 4, 5, 6, 7])}"
        last, step = max(times), round((times[-1] - times[0]) / (n - 1), 2)
        yield f"FORECAST.ETS({last + pick([1, 2, 3.5, 13]) * step},{a},{t}{tail})"
        yield f"FORECAST.ETS.CONFINT({last + pick([1, 5, 2.5]) * step},{a},{t},0.9{tail})"
        for kind in random.sample(range(1, 8), 2) + [8]:
            yield f"FORECAST.ETS.STAT({a},{t},{kind}{tail})"
        yield f"FORECAST.ETS.SEASONALITY({a},{t})"
    y, t = "{10;12;11;15;18}", "{1;2;3;4;5}"
    for season, fill, join in ((1.5, 1, 1), (-1, 1, 1), (8761, 1, 1), (0, 2, 1), (0, 1, 0), (0, 1, 8), (0, 1, 1.5)):
        yield f"FORECAST.ETS(6,{y},{t},{season},{fill},{join})"
    for at in (0, 1, 3, 4.5, 5):
        yield f"FORECAST.ETS({at},{y},{t},0)"
    yield f"FORECAST.ETS(9,{y},{{1;2;3;4;9}},0)"


def main():
    app = win32com.client.DispatchEx("Excel.Application")
    try:
        app.DisplayAlerts = False
        app.AutomationSecurity = 3
        book = app.Workbooks.Add()
        asked = [*formulas(), *longer()]
        target = book.Worksheets(1).Range(f"A1:A{len(asked)}")
        target.Formula2 = [("=" + text,) for text in asked]
        values = [row[0] for row in target.Value2]
        book.Close(False)
        build = f"Microsoft Excel {app.Version}.{app.Build}"
    finally:
        app.Quit()
    rows = [[text, ERRORS[value] if isinstance(value, int) else value] for text, value in zip(asked, values)]
    with open(OUT, "w", encoding="utf-8", newline="\n") as file:
        file.write('{\n"producer": ' + json.dumps(build) + ',\n"formulas": [\n')
        file.write(",\n".join(json.dumps(row) for row in rows))
        file.write("\n]\n}\n")


if __name__ == "__main__":
    main()
