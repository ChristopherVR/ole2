param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-editing-fixture.ps1
# Shared, array and data table formulas, names, hyperlinks, comments, validation,
# conditional formats, a filter, a chart and a pivot table, for edit tests.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
[void][IO.Directory]::CreateDirectory($out)
$app=$null;$book=$null
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false
    $app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Add()
    while($book.Worksheets.Count -lt 5){[void]$book.Worksheets.Add([Type]::Missing,$book.Worksheets.Item($book.Worksheets.Count))}
    $s=$book.Worksheets.Item(1);$s.Name='Formulas'
    foreach($r in 1..10){$s.Cells.Item($r,1).Value2=$r}
    $s.Range('B1:B10').Formula='=A1*2+$A$1'
    $s.Range('F1:F9').Formula='=A1&"x"'
    $s.Range('D1:D3').FormulaArray='=A1:A3*2'
    $s.Range('D5').FormulaArray='=SUM(A1:A3*2)'
    $s.Range('H1').Formula='=B1'
    foreach($r in 2..4){$s.Cells.Item($r,7).Value2=$r*10}
    [void]$s.Range('G1:H4').Table([Type]::Missing,$s.Range('A1'))
    $s.Rows.Item(13).RowHeight=30;$s.Range('A14').Value2=1
    $l=$book.Worksheets.Item(2);$l.Name='Lists'
    foreach($r in 1..4){$l.Range("A$r").Formula=@('Red','Green','Blue','White')[$r-1]}
    [void]$book.Names.Add('Colours','=Lists!$A$1:$A$4')
    $d=$book.Worksheets.Item(3);$d.Name='Data'
    $d.Range('A1').Formula='Item';$d.Range('B1').Formula='Count'
    foreach($r in 2..6){$d.Range("A$r").Formula="Item $($r-1)";$d.Cells.Item($r,2).Value2=$r*3}
    [void]$s.Names.Add('Local','=Formulas!$A$2');[void]$d.Names.Add('Local','=Data!$B$2')
    [void]$d.Range('A1:B6').AutoFilter(2,'>6')
    $shape=$d.Shapes.AddChart(51,200,10,300,200);$shape.Chart.SetSourceData($d.Range('A1:B6'))
    $e=$book.Worksheets.Item(4);$e.Name='Extras'
    [void]$e.Hyperlinks.Add($e.Range('A1'),'https://example.com/path?q=1','frag','Tip text','Web link')
    [void]$e.Hyperlinks.Add($e.Range('A2:B3'),'','Data!B2',[Type]::Missing,'Internal')
    [void]$e.Hyperlinks.Add($e.Range('A4'),'mailto:someone@example.com')
    [void]$e.Hyperlinks.Add($e.Range('A5'),'other.xls','Sheet1!A1')
    [void]$e.Range('C1').AddComment('First note');[void]$e.Range('C2').AddComment("Second`nnote 日本")
    $e.Range('C2').Comment.Visible=$true
    $v=$e.Range('D1:D5').Validation;$v.Delete();[void]$v.Add(3,1,1,'=Colours');$v.ErrorTitle='Bad';$v.ErrorMessage='Pick a colour';$v.InputTitle='Colour';$v.InputMessage='Choose'
    $v=$e.Range('D7').Validation;$v.Delete();[void]$v.Add(3,2,1,'a,b,c')
    $v=$e.Range('E1:E5,E8').Validation;$v.Delete();[void]$v.Add(1,3,1,'1','=A9+10');$v.IgnoreBlank=$false
    $v=$e.Range('F1:F5').Validation;$v.Delete();[void]$v.Add(7,1,1,'=LEN(F1)<5')
    foreach($r in 1..5){$e.Cells.Item($r,8).Value2=$r}
    $c=$e.Range('H1:H5').FormatConditions.Add(1,5,'=3');$c.Font.Bold=$true;$c.Font.Color=255;$c.Interior.Color=65535
    $c=$e.Range('H1:H5').FormatConditions.Add(1,1,'=1','=2');$c.Font.Italic=$true;$c.Borders.LineStyle=1
    $c=$e.Range('I1:I5').FormatConditions.Add(2,[Type]::Missing,'=H1=$H$2');$c.Interior.Color=5287936
    $e.Range('K1').Formula='Protected neighbour'
    $p=$book.Worksheets.Item(5);$p.Name='Pivot'
    $d.AutoFilterMode=$false;[void]$d.Range('A1:B6').AutoFilter(2,'>6')
    $cache=$book.PivotCaches().Create(1,'Data!R1C1:R6C2',1)
    $pt=$cache.CreatePivotTable('Pivot!R3C1','Totals',$true,1)
    $pt.PivotFields('Item').Orientation=1;[void]$pt.AddDataField($pt.PivotFields('Count'))
    $s.Range('J1').Formula='=Lists!A1&Local'
    $s.Range('J2').Formula='=SUM(Data!B2:B4)'
    $s.Range('J3').Formula='=Data!Local'
    $s.Activate()
    $props=$book.BuiltinDocumentProperties
    foreach($entry in @(@('Author','Fixture Author'),@('Title','Owned editing fixture'),@('Company','Fixture Organization'))){
        $property=[System.__ComObject].InvokeMember('Item','GetProperty',$null,$props,@($entry[0]))
        [void][System.__ComObject].InvokeMember('Value','SetProperty',$null,$property,@($entry[1]))
    }
    $book.RemovePersonalInformation=$true;$book.CheckCompatibility=$false
    $book.SaveAs((Join-Path $out 'workbook-editing.xls'),56)
    Write-Output (Join-Path $out 'workbook-editing.xls')
} finally {
    try{if($null -ne $book){$book.Close($false);[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)}}finally{
        if($null -ne $app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
        [GC]::Collect();[GC]::WaitForPendingFinalizers()
    }
}
