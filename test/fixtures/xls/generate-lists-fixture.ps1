param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-lists-fixture.ps1
# workbook-lists.xls: lists with totals, filters and looks, sheet filters, structured references and query tables.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$m=[Type]::Missing
$app=$null;$book=$null;$data=$null
function Set-Data($sheet){
    $rows=@(@('Item','Price','Qty','Flag'),@('Tea','4','3','TRUE'),@('Milk','5','2','FALSE'),@('Salt','6','1','TRUE'),@('','7','5','FALSE'),@('Toast','8','4','TRUE'))
    for($r=0;$r -lt 6;$r++){for($c=0;$c -lt 4;$c++){$sheet.Cells.Item($r+2,$c+2).Formula=$rows[$r][$c]}}
}
function Add-List($sheet,[string]$range,[string]$name,[int]$header=1){$t=$sheet.ListObjects.Add(1,$sheet.Range($range),$m,$header);$t.Name=$name;return $t}
try {
    $data=Join-Path ([IO.Path]::GetTempPath()) "lists-$PID"
    [void](New-Item -ItemType Directory $data)
    Set-Content (Join-Path $data 'items.csv') @('Item,Price','Tea,4','Milk,5')
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false
    $app.AutomationSecurity=3;$app.EnableEvents=$false
    while(-not $app.Ready){Start-Sleep -Milliseconds 200}
    $book=$app.Workbooks.Add(-4167)
    $names='Totals','Filters','Colour','Bare','Refs','Values','Dynamic','Text query','List query'
    $book.Worksheets.Item(1).Name=$names[0]
    foreach($name in $names|Select-Object -Skip 1){$s=$book.Worksheets.Add($m,$book.Worksheets.Item($book.Worksheets.Count));$s.Name=$name}
    foreach($i in 1..7){Set-Data $book.Worksheets.Item($i)}

    $s=$book.Worksheets.Item(1);$t=Add-List $s 'B2:E7' 'Goods';$t.ShowTotals=$true;$t.TableStyle='TableStyleLight9'
    $t.ListColumns.Item(2).TotalsCalculation=2;$t.ListColumns.Item(3).TotalsCalculation=1
    $s.Range('E8').Formula='=MAX(Goods[Price])';$t.ShowTableStyleFirstColumn=$true

    $s=$book.Worksheets.Item(2);$t=Add-List $s 'B2:E7' 'Filtered'
    [void]$t.Range.AutoFilter(1,[string[]]@('Tea','Milk','Salt'),7);[void]$t.Range.AutoFilter(2,'>4',1,'<=6')

    $s=$book.Worksheets.Item(3);$s.Range('C4').Interior.Color=255;$s.Range('C6').Interior.Color=255
    $t=Add-List $s 'B2:E7' 'Coloured';[void]$t.Range.AutoFilter(2,255,8)

    $s=$book.Worksheets.Item(4);$t=Add-List $s 'B2:E7' 'Bare';$t.ShowHeaders=$false;$t.TableStyle='';$t.ShowTableStyleColumnStripes=$true

    $s=$book.Worksheets.Item(5);$t=Add-List $s 'B2:E7' 'T';$t.ShowTotals=$true;$t.ListColumns.Item(4).TotalsCalculation=0;$t.ListColumns.Item(3).TotalsCalculation=1
    $refs='SUM(T[Price])','T[@Price]*T[@Qty]','SUM(T[[Price]:[Qty]])','ROWS(T[#All])','COUNTA(T[#Headers])','T[[#Totals],[Qty]]','SUM(T[[#Data],[#Totals],[Qty]])','COLUMNS(T)','SUM(T[@[Price]:[Qty]])'
    for($i=0;$i -lt $refs.Count;$i++){$s.Cells.Item($i+3,8).Formula="'"+$refs[$i];$s.Cells.Item($i+3,7).Formula='='+$refs[$i]}

    $s=$book.Worksheets.Item(6);[void]$s.Range('B2:E7').AutoFilter(1,[string[]]@('Tea','Milk','Salt','='),7);[void]$s.Range('B2:E7').AutoFilter(3,'2',3)
    $s=$book.Worksheets.Item(7);[void]$s.Range('B2:E7').AutoFilter(2,33,11)

    # A query table is only saved after a refresh; the fixture then names a neutral path.
    $s=$book.Worksheets.Item(8);$q=$s.QueryTables.Add("TEXT;$data\items.csv",$s.Range('$B$2'));$q.Name='Items'
    $q.TextFileCommaDelimiter=$true;$q.TextFilePlatform=1252;[void]$q.Refresh($false)
    $q.Connection='TEXT;C:\Data\items.csv'
    $q.TextFileTabDelimiter=$false;$q.TextFileCommaDelimiter=$true;$q.TextFilePlatform=1252;$q.TextFileStartRow=2
    $driver='ODBC;Driver={Microsoft Access Text Driver (*.txt, *.csv)};Dbq='
    $s=$book.Worksheets.Item(9);$t=$s.ListObjects.Add(0,[object]"$driver$data;Extensions=csv;",$m,$m,[object]$s.Range('$B$2'));$q=$t.QueryTable
    $q.CommandText=@('select * from items.csv');[void]$q.Refresh($false);$t.Name='Fetched'
    $q.Connection="$($driver)C:\Data;Extensions=csv;"

    $book.Worksheets.Item(1).Activate()
    $props=$book.BuiltinDocumentProperties
    foreach($entry in @(@('Author','Fixture Author'),@('Title','Owned lists fixture'),@('Company','Fixture Organization'))){
        $property=[System.__ComObject].InvokeMember('Item','GetProperty',$null,$props,@($entry[0]))
        [void][System.__ComObject].InvokeMember('Value','SetProperty',$null,$property,@($entry[1]))
    }
    $book.RemovePersonalInformation=$true;$book.CheckCompatibility=$false
    $book.SaveAs((Join-Path $out 'workbook-lists.xls'),56);$book.Close($false);$book=$null
} finally {
    if($book){$book.Close($false)}
    if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
    if($data){Remove-Item -Recurse -Force -LiteralPath $data -Confirm:$false}
}
