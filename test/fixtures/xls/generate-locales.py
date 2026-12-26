"""Original neutral content; no source workbooks or personal documents.

python test/fixtures/xls/generate-locales.py   (Windows, Excel, pywin32)
Writes src/legacy-excel-locale-data.ts and workbook-locales.json. Names of months and days are what
TEXT returns with a language code such as [$-407]; the other settings are the defaults that Windows
has for a region, whatever the regional settings of this computer are. Nothing is changed.
"""
import json
import os
import subprocess
import tempfile
import win32com.client

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(HERE, "..", "..", "..", "src", "legacy-excel-locale-data.ts")
NAMES = """en-US en-GB en-CA en-AU en-IE en-NZ en-ZA en-IN de-DE de-AT de-CH fr-FR fr-BE fr-CA fr-CH es-ES es-MX es-AR es-CO es-CL
it-IT it-CH nl-NL nl-BE pt-PT pt-BR sv-SE da-DK nb-NO nn-NO fi-FI is-IS pl-PL cs-CZ sk-SK hu-HU ro-RO bg-BG hr-HR sl-SI sr-Latn-RS et-EE
lv-LV lt-LT ru-RU uk-UA be-BY el-GR tr-TR he-IL ja-JP zh-CN zh-TW zh-HK ko-KR vi-VN id-ID ms-MY ca-ES eu-ES gl-ES af-ZA cy-GB ga-IE
mt-MT sq-AL mk-MK kk-KZ az-Latn-AZ ka-GE hy-AM hi-IN th-TH ar-EG""".split()
READ = """
$rows = foreach ($n in '%s' -split ' ') {
  $c = New-Object System.Globalization.CultureInfo($n, $false); $d = $c.DateTimeFormat; $f = $c.NumberFormat
  [pscustomobject]@{ name=$c.Name; lcid=$c.LCID; date=$d.ShortDatePattern; long=$d.LongDatePattern; time=$d.LongTimePattern; dateSep=$d.DateSeparator
    timeSep=$d.TimeSeparator; dec=$f.NumberDecimalSeparator; group=$f.NumberGroupSeparator; sizes=@($f.NumberGroupSizes); cur=$f.CurrencySymbol
    pos=$f.CurrencyPositivePattern; neg=$f.CurrencyNegativePattern; list=$c.TextInfo.ListSeparator; ansi=$c.TextInfo.ANSICodePage }
}
[IO.File]::WriteAllText('%s', (ConvertTo-Json @($rows) -Depth 4), (New-Object Text.UTF8Encoding $false))
"""
SAMPLES = ["d mmmm yyyy", "ddd, mmm d", "h:mm AM/PM", "mmmmm yy", "dddd h:mm:ss a/p", "#,##0.00"]
# Rules of the codes themselves, all for one moment.
RULES = """[$-FC19]d mmmm|[$-FC19]mmmm yyyy|[$-FC19]d mmm|[$-FC22]d mmmm|[$-FC15]d mmmm|[$-FC23]d mmmm|[$-de-DE]mmmm|[$-fr-FR]dddd|[$-7]mmmm
[$-9]mmmm|[$-c]mmmm|[$-19]d mmmm|[$-407]mmmm;|[$-0407]mmmm|[$-00000407]mmmm|[$-1000407]mmmm|[$-10407]mmmm|[$-407]mmmm [$-40c]mmmm
mmmm [$-407]mmmm|[$-407]0.0;[$-40c]mmmm|[$€-407]0.00|[$€-407] mmmm|[$-407]General|[$-41F]h:mm a/p|[$-408]h a/p|[$-F800]dddd, mmmm dd, yyyy
[$-F400]h:mm:ss AM/PM|[$-F800]|[$-F400]|e|ee|b|bbbb|aaa|aaaa|ddddd|mmmmmm|[$-419]mmmmm|h:mm a/p|h:mm A/P|h:mm Am/Pm""".replace("\n", "|").split("|")
MOMENTS = [43831.02, 43862.7, 43893.5, 43924.3, 43955.9, 43986.6, 44017.4, 44048.8, 44079.1, 44110.7, 44141.2, 44172.95]


def main():
    path = os.path.join(tempfile.gettempdir(), "ole2-locales.json")
    subprocess.run(["powershell.exe", "-NoProfile", "-Command", READ % (" ".join(NAMES), path)], check=True, stdin=subprocess.DEVNULL)
    with open(path, encoding="utf-8") as file:
        rows = json.load(file)
    os.remove(path)
    app = win32com.client.DispatchEx("Excel.Application")
    try:
        app.DisplayAlerts = False
        app.AutomationSecurity = 3
        sheet = app.Workbooks.Add().Worksheets(1)

        def ask(pairs):
            area = sheet.Range(sheet.Cells(1, 1), sheet.Cells(len(pairs), 1))
            area.Formula = [('=TEXT(%s,"%s")' % pair,) for pair in pairs]
            return ["#VALUE!" if isinstance(line[0], int) else line[0] for line in area.Value]

        texts = {}
        languages = []
        lines = []
        for row in rows:
            code = "%X" % row["lcid"]
            months = [43831 + 31 * i - (0 if i < 3 else 2) for i in range(12)]
            days = [43835 + i for i in range(7)]
            asked = [(d, f"[$-{code}]{f}") for f in ("mmmm", "mmm") for d in months] + [(d, f"[$-{code}]{f}") for f in ("dddd", "ddd") for d in days]
            asked += [(0.3, f"[$-{code}]AM/PM"), (0.7, f"[$-{code}]AM/PM")]
            names = ask(asked)
            fields = [names[:12], names[12:24], names[24:31], names[31:38], names[38:]]
            if row["name"][:2] in ("ru", "uk", "be"):
                full = [text.split(" ")[1] for text in ask([(d, f"[$-FC{code[-2:]}]d mmmm") for d in months])]
                short = [text.split(" ")[1] for text in ask([(d, f"[$-FC{code[-2:]}]d mmm") for d in months])]
                fields += [full, short]
            language = "|".join(";".join(field) for field in fields)
            if language not in languages:
                languages.append(language)
            order = "".join(sorted("dMy", key=row["date"].index)).lower()
            settings = [row["name"], code, languages.index(language), row["dec"], row["group"], row["list"], order, row["dateSep"], row["timeSep"],
                        row["cur"], row["pos"], row["neg"], row["ansi"], row["long"], row["time"], row["date"], ",".join(map(str, row["sizes"]))]
            lines.append(json.dumps(settings, ensure_ascii=True))
            index = NAMES.index(row["name"])
            texts[row["name"]] = ask([(MOMENTS[(index + i * 5) % 12], f"[$-{code}]{f}") for i, f in enumerate(SAMPLES)])
        rules = dict(zip(RULES, ask([(43862.7, rule) for rule in RULES])))
    finally:
        for item in list(app.Workbooks):
            item.Close(False)
        app.Quit()
    with open(DATA, "w", encoding="utf-8", newline="\n") as file:
        file.write("/**\n * Regional settings of Windows and the names Excel uses with them. Written by\n * `test/fixtures/xls/generate-locales.py`; do not edit.\n *\n * @module legacy-excel-locale-data\n */\n")
        file.write("/** Months, short months, days, short days, morning and afternoon; some languages also have names of months within a date. */\nexport const LANGUAGES: readonly string[] = [\n")
        file.writelines("\t'%s',\n" % language.replace("\\", "\\\\").replace("'", "\\'") for language in languages)
        file.write("];\n\n/** Name, language code, language, decimal, thousands and list separator, order of a date, its separator and that of a time, currency,\n * patterns of positive and negative amounts, code page, long date, long time, short date and sizes of the digit groups. */\n")
        file.write("export const REGIONS: readonly (readonly [string, string, number, string, string, string, string, string, string, string, number, number, number, string, string, string, string])[] = [\n")
        file.writelines(f"\t{line},\n" for line in lines)
        file.write("];\n")
    with open(os.path.join(HERE, "workbook-locales.json"), "w", encoding="utf-8", newline="\n") as file:
        json.dump({"formats": SAMPLES, "moments": MOMENTS, "names": NAMES, "texts": texts, "at": 43862.7, "rules": rules}, file, ensure_ascii=False, indent=1)
        file.write("\n")


main()
