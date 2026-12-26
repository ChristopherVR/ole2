param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-phonetic-fixture.ps1
# workbook-phonetic.xls: phonetic guides. Excel only has commands for them when an East Asian language is
# set up, so this script writes them in a small .xlsx file that Excel then saves as .xls.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$x='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
$main='xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
$rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$ct='application/vnd.openxmlformats-officedocument.spreadsheetml'
$city=-join[char[]](0x6771,0x4eac,0x90fd);$kana=-join[char[]](0x30c8,0x30a6,0x30ad,0x30e7,0x30a6);$hira=-join[char[]](0x3068,0x3046,0x304d,0x3087,0x3046)
$rows=-join(0..3|ForEach-Object{'<row r="{0}"><c r="A{0}" t="s"><v>{1}</v></c></row>' -f ($_+1),$_})
$parts=[ordered]@{
'[Content_Types].xml'="$x<Types xmlns=`"http://schemas.openxmlformats.org/package/2006/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/xl/workbook.xml`" ContentType=`"$ct.sheet.main+xml`"/><Override PartName=`"/xl/sheet1.xml`" ContentType=`"$ct.worksheet+xml`"/><Override PartName=`"/xl/sharedStrings.xml`" ContentType=`"$ct.sharedStrings+xml`"/><Override PartName=`"/xl/styles.xml`" ContentType=`"$ct.styles+xml`"/></Types>"
'_rels/.rels'="$x<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/officeDocument`" Target=`"xl/workbook.xml`"/></Relationships>"
'xl/workbook.xml'="$x<workbook $main xmlns:r=`"$rel`"><sheets><sheet name=`"Guides`" sheetId=`"1`" r:id=`"rId1`"/></sheets></workbook>"
'xl/_rels/workbook.xml.rels'="$x<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/worksheet`" Target=`"sheet1.xml`"/><Relationship Id=`"rId2`" Type=`"$rel/sharedStrings`" Target=`"sharedStrings.xml`"/><Relationship Id=`"rId3`" Type=`"$rel/styles`" Target=`"styles.xml`"/></Relationships>"
'xl/sheet1.xml'="$x<worksheet $main><sheetData>$rows</sheetData><phoneticPr fontId=`"1`"/></worksheet>"
'xl/sharedStrings.xml'="$x<sst $main count=`"4`" uniqueCount=`"4`"><si><t>$city</t><rPh sb=`"0`" eb=`"2`"><t>$kana</t></rPh><rPh sb=`"2`" eb=`"3`"><t>$($kana[0])</t></rPh><phoneticPr fontId=`"1`"/></si><si><t>$city</t><rPh sb=`"0`" eb=`"3`"><t>$hira</t></rPh><phoneticPr fontId=`"1`" type=`"Hiragana`" alignment=`"center`"/></si><si><r><t>ab</t></r><r><rPr><b/><sz val=`"11`"/><rFont val=`"Arial`"/></rPr><t>cd</t></r><rPh sb=`"1`" eb=`"3`"><t>xyz</t></rPh><phoneticPr fontId=`"1`" type=`"noConversion`" alignment=`"distributed`"/></si><si><t>plain</t></si></sst>"
'xl/styles.xml'="$x<styleSheet $main><fonts count=`"2`"><font><sz val=`"11`"/><name val=`"Arial`"/></font><font><sz val=`"6`"/><name val=`"Arial`"/></font></fonts><fills count=`"2`"><fill><patternFill patternType=`"none`"/></fill><fill><patternFill patternType=`"gray125`"/></fill></fills><borders count=`"1`"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count=`"1`"><xf numFmtId=`"0`" fontId=`"0`" fillId=`"0`" borderId=`"0`"/></cellStyleXfs><cellXfs count=`"1`"><xf numFmtId=`"0`" fontId=`"0`" fillId=`"0`" borderId=`"0`" xfId=`"0`"/></cellXfs></styleSheet>"
}
$file=Join-Path ([IO.Path]::GetTempPath()) "phonetic-$PID.xlsx"
$zip=[IO.Compression.ZipFile]::Open($file,'Create')
foreach($name in $parts.Keys){$w=[IO.StreamWriter]::new($zip.CreateEntry($name).Open(),[Text.UTF8Encoding]::new($false));$w.Write($parts[$name]);$w.Dispose()}
$zip.Dispose()
$app=$null;$book=$null
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false
    $app.AutomationSecurity=3;$app.EnableEvents=$false
    while(-not $app.Ready){Start-Sleep -Milliseconds 200}
    $book=$app.Workbooks.Open($file)
    $book.Author='Fixture Author';$book.Title='Owned phonetic fixture'
    $book.RemovePersonalInformation=$true;$book.CheckCompatibility=$false
    $book.SaveAs((Join-Path $out 'workbook-phonetic.xls'),56)
} finally {
    if($book){$book.Close($false)}
    if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
    Remove-Item -LiteralPath $file
}
