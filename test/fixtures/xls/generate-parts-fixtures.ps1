param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-parts-fixtures.ps1
# workbook-controls.xls: form controls, ActiveX controls, an embedded workbook, a camera picture and custom views.
# workbook-tables.xls: two lists, a query table and a list mapped to an XML schema.
# workbook-chart-parts.xls: trend lines, error bars, labels, drop lines, bars, a data table and the rarer chart types.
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

    $book=New-Book @('Form','List data','Objects')
    $s=$book.Worksheets.Item(1);$l=$book.Worksheets.Item(2);$o=$book.Worksheets.Item(3)
    Set-Rows $l @(@('Red'),@('Green'),@('Blue'),@('Black'))
    function Add-Control([int]$type,[double[]]$place,[string]$name,[hashtable]$set){
        $shape=$s.Shapes.AddFormControl($type,$place[0],$place[1],$place[2],$place[3]);$shape.Name=$name
        foreach($key in $set.Keys|Sort-Object){if($key -eq 'Text'){$shape.DrawingObject.Caption=$set[$key]}else{Set-Member $shape.ControlFormat $key $set[$key]}}
    }
    Add-Control 0 @(10,10,72,24) 'button' @{Text='Run'}
    Add-Control 1 @(10,40,96,17) 'check' @{Text='Check';LinkedCell='$J$2';Value=1}
    Add-Control 7 @(10,80,96,17) 'one' @{Text='One';LinkedCell='$J$4'}
    Add-Control 7 @(10,100,96,17) 'two' @{Text='Two';Value=1}
    Add-Control 4 @(150,10,120,80) 'box' @{Text='Choose'}
    Add-Control 7 @(160,25,60,17) 'inside' @{Text='A';LinkedCell='$J$5'}
    Add-Control 5 @(10,120,72,17) 'label' @{Text='A label'}
    Add-Control 9 @(10,150,15,30) 'spinner' @{LinkedCell='$J$6';Max=50;Min=1;SmallChange=2;Value=7}
    Add-Control 8 @(150,150,96,15) 'scroll' @{LargeChange=20;Max=200;Value=40}
    Add-Control 6 @(10,260,96,72) 'list' @{LinkedCell='$J$8';ListFillRange="'List data'!`$A`$1:`$A`$4";Value=2}
    Add-Control 2 @(10,350,96,17) 'drop' @{DropDownLines=3;ListFillRange="'List data'!`$A`$1:`$A`$4";Value=4}
    $x=$o.OLEObjects().Add('Forms.CheckBox.1',$m,$m,$m,$m,$m,$m,10,10,100,20);$x.Name='CheckX';$x.LinkedCell='$A$1'
    $x=$o.OLEObjects().Add('Forms.ComboBox.1',$m,$m,$m,$m,$m,$m,150,10,100,20);$x.Name='ComboX';$x.ListFillRange="'List data'!`$A`$1:`$A`$4"
    [void]$s.Range('A1:B3').Copy();$o.Activate();[void]$o.Range('A10').Select();$o.Pictures().Paste($true).Name='Camera';$app.CutCopyMode=0
    [void]$book.CustomViews.Add('First',$true,$true);$l.Rows.Item(2).Hidden=$true;[void]$book.CustomViews.Add('Second',$true,$true)
    Save-Book $book 'workbook-controls.xls' 'Owned controls fixture'

    $book=New-Book @('Lists','Import','Mapped','Other')
    $s=$book.Worksheets.Item(1)
    Set-Rows $s @(@('Name','Quantity','Price','Sum'),@('a','1','2.5'),@('b','2','3.5'),@('c','3','4.5'))
    $t=$s.ListObjects.Add(1,$s.Range('A1:D4'),$m,1);$t.Name='Items';$t.ShowTotals=$true
    $t.ListColumns.Item(4).DataBodyRange.Formula='=[@Quantity]*[@Price]+Lists!$H$1'
    $s.Range('C5').Formula='=MAX(Lists!$H$1,3)'
    [void]$t.Range.AutoFilter(2,'>1')
    [void]$t.Sort.SortFields.Add($s.Range('B2:B4'),0,2);$t.Sort.Apply()
    $t=$s.ListObjects.Add(1,$s.Range('F3:G5'),$m,2);$t.Name='Second'
    $book.Worksheets.Item(4).Range('A1').Formula='=SUM(Items[Quantity])'
    $q=$book.Worksheets.Item(2)
    # A query table is only saved after a refresh; the fixture then names a neutral path.
    $text=Join-Path ([IO.Path]::GetTempPath()) "import-$PID.txt"
    Set-Content $text @('a,b','1,2','3,4')
    $t=$q.QueryTables.Add("TEXT;$text",$q.Range('A1'));$t.Name='Import';$t.TextFileCommaDelimiter=$true
    [void]$t.Refresh($false);Remove-Item $text
    $t.Connection='TEXT;C:\Data\import.txt';$t.WorkbookConnection.Name='Import'
    $schema=@'
<?xml version="1.0"?>
<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema"><xs:element name="Root"><xs:complexType><xs:sequence><xs:element name="Row" maxOccurs="unbounded"><xs:complexType><xs:sequence><xs:element name="A" type="xs:string"/><xs:element name="B" type="xs:double"/></xs:sequence></xs:complexType></xs:element></xs:sequence></xs:complexType></xs:element></xs:schema>
'@
    $map=$book.XmlMaps.Add($schema,'Root');$map.Name='Map'
    $p=$book.Worksheets.Item(3)
    $t=$p.ListObjects.Add(1,$p.Range('A1:B3'),$m,2);$t.Name='Rows'
    $t.ListColumns.Item(1).XPath.SetValue($map,'/Root/Row/A');$t.ListColumns.Item(2).XPath.SetValue($map,'/Root/Row/B')
    Save-Book $book 'workbook-tables.xls' 'Owned tables fixture'

    $book=New-Book @('Data','Charts')
    $d=$book.Worksheets.Item(1);$s=$book.Worksheets.Item(2)
    Set-Rows $d @(@('Point','Open','High','Low','Close'),@('1','4','9','2','6'),@('2','6','11','5','9'),@('3','9','12','7','8'),@('4','8','14','6','13'),@('5','13','15','9','10'))
    $script:slot=0
    function Add-Chart([string]$name,[int]$type,[string[]]$columns){
        $left=10+250*($script:slot%3);$top=10+180*[Math]::Floor($script:slot/3);$script:slot++
        $h=$s.ChartObjects().Add($left,$top,240,170);$h.Name=$name;$ch=$h.Chart
        while($ch.SeriesCollection().Count){[void]$ch.SeriesCollection(1).Delete()}
        foreach($col in $columns){$e=$ch.SeriesCollection().NewSeries();$e.Name="=Data!`$$col`$1";$e.Values="=Data!`$$col`$2:`$$col`$6";$e.XValues='=Data!$A$2:$A$6'}
        if($type -ne 15){Set-Member $ch 'ChartType' $type};return $ch
    }
    $k=Add-Chart 'Trends' -4169 @('B')
    [void]$k.SeriesCollection(1).Trendlines().Add(3,2,$m,1,0.5,$m,$true,$true,'Curve')
    [void]$k.SeriesCollection(1).ErrorBar(1,1,1,2)
    [void]$k.SeriesCollection(1).ErrorBar(-4168,1,-4114,'=Data!$D$2:$D$6','=Data!$D$2:$D$6')
    $k=Add-Chart 'Labels' 51 @('B','C')
    $k.SeriesCollection(1).HasDataLabels=$true;$k.SeriesCollection(1).DataLabels().ShowCategoryName=$true
    $k.HasDataTable=$true
    $k=Add-Chart 'Lines' 4 @('B','E');$k.ChartGroups(1).HasDropLines=$true;$k.ChartGroups(1).HasHiLoLines=$true;$k.ChartGroups(1).HasUpDownBars=$true
    $k=Add-Chart 'Stock' 4 @('B','C','D','E');Set-Member $k 'ChartType' 89
    $k=Add-Chart 'Radar' 81 @('B','C')
    $k=Add-Chart 'Surface' 83 @('B','C','D')
    $k=Add-Chart 'Pie of pie' 68 @('C')
    $k=Add-Chart 'Columns 3-D' 54 @('B','C');$k.Rotation=30;$k.Elevation=20
    $k=Add-Chart 'Bubbles' -4169 @('B');$k.SeriesCollection(1).ChartType=15;$k.SeriesCollection(1).BubbleSizes='=Data!R2C3:R6C3'
    Save-Book $book 'workbook-chart-parts.xls' 'Owned chart parts fixture'
    $book=$null
} finally {
    if($book){try{$book.Close($false)}catch{}}
    if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
    [GC]::Collect();[GC]::WaitForPendingFinalizers()
}
