param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-chart-drawings-fixture.ps1
# workbook-chart-drawings.xls: a pivot chart, and shapes inside a chart and a chart sheet.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$m=[Type]::Missing
$app=$null;$book=$null
function Set-Member($object,[string]$name,$value){[void][System.__ComObject].InvokeMember($name,'SetProperty',$null,$object,@($value))}
function New-Book([string[]]$names){
    $book=$app.Workbooks.Add(-4167);$book.Worksheets.Item(1).Name=$names[0]
    foreach($name in $names|Select-Object -Skip 1){$s=$book.Worksheets.Add($m,$book.Worksheets.Item($book.Worksheets.Count));$s.Name=$name}
    return $book
}
function Save-Book($book,[string]$file,[string]$title){
    $book.Worksheets.Item(1).Activate()
    $props=$book.BuiltinDocumentProperties
    foreach($entry in @(@('Author','Fixture Author'),@('Title',$title),@('Company','Fixture Organization'))){
        $property=[System.__ComObject].InvokeMember('Item','GetProperty',$null,$props,@($entry[0]))
        [void][System.__ComObject].InvokeMember('Value','SetProperty',$null,$property,@($entry[1]))
    }
    $book.RemovePersonalInformation=$true;$book.CheckCompatibility=$false
    $book.SaveAs((Join-Path $out $file),56);$book.Close($false)
}
function Set-Rows($sheet,$rows){for($r=0;$r -lt $rows.Count;$r++){for($c=0;$c -lt $rows[$r].Count;$c++){$sheet.Cells.Item($r+1,$c+1).Formula=[string]$rows[$r][$c]}}}
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false
    $app.AutomationSecurity=3;$app.EnableEvents=$false

    $book=New-Book @('Pivot','Data','Plain')
    $p=$book.Worksheets.Item(1);$d=$book.Worksheets.Item(2);$s=$book.Worksheets.Item(3)
    Set-Rows $d @(@('Key','Kind','Amount'),@('a','x','1'),@('a','y','2'),@('b','x','3'),@('b','y','4'),@('c','x','5'),@('c','y','6'))
    $t=$book.PivotCaches().Create(1,'Data!R1C1:R7C3',1).CreatePivotTable("'Pivot'!R3C1",'Table',$true,1)
    $t.PivotFields('Key').Orientation=1;$t.PivotFields('Kind').Orientation=2;[void]$t.AddDataField($t.PivotFields('Amount'))
    $c=$p.ChartObjects().Add(300,20,360,220).Chart;$c.SetSourceData($t.TableRange1);$c.ChartType=51

    $o=$s.ChartObjects().Add(100,60,360,220);$o.Name='Drawn';$c=$o.Chart;$c.ChartType=51;$c.SetSourceData($d.Range('C2:C7'))
    $b=$c.Shapes.AddShape(1,30,40,90,50);$b.Name='Box';$b.Rotation=15;$b.Fill.ForeColor.RGB=255;$b.TextFrame.Characters().Text='In chart'
    $b=$c.Shapes.AddTextbox(1,150,20,80,30);$b.Name='Text';$b.TextFrame.Characters().Text='Note'
    $c.Shapes.AddLine(10,10,100,100).Name='Line'
    $c.Shapes.AddShape(1,200,120,40,30).Name='A';$c.Shapes.AddShape(9,250,150,40,40).Name='B'
    $c.Shapes.Range(@('A','B')).Group().Name='Group'
    $c=$book.Charts.Add($m,$book.Worksheets.Item(3));$c.Name='Chart';$c.ChartType=4;$c.SetSourceData($d.Range('C2:C7'))
    $c.Shapes.AddShape(5,100,50,200,100).Name='Round'
    Save-Book $book 'workbook-chart-drawings.xls' 'Owned chart drawings fixture'
} finally {
    if($book){try{$book.Close($false)}catch{}}
    if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
    [GC]::Collect();[GC]::WaitForPendingFinalizers()
}
