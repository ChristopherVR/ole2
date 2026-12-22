param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-biff5-objects-fixture.ps1
# Excel 5.0/95 file with charts, shapes, controls, a filter, scenarios, pivot tables,
# a macro sheet and a dialog sheet.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
[void][IO.Directory]::CreateDirectory($out)
$dot=Join-Path ([IO.Path]::GetTempPath()) "dot-$PID.png"
$app=$null;$book=$null
try {
    [IO.File]::WriteAllBytes($dot,[Convert]::FromBase64String('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='))
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false
    $app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Add();$book.CheckCompatibility=$false
    while($book.Worksheets.Count -lt 3){[void]$book.Worksheets.Add([Type]::Missing,$book.Worksheets.Item($book.Worksheets.Count))}
    $data=$book.Worksheets.Item(1);$data.Name='Data';$s=$book.Worksheets.Item(2);$s.Name='Shapes';$p=$book.Worksheets.Item(3);$p.Name='Pivot'
    $row=1
    foreach($line in 'Region,Item,Units,Price','North,Tea,1,1.5','South,Milk,2,3','East,Tea,3,4.5','North,Milk,4,6'){
        $col=1;foreach($text in $line.Split(',')){$data.Cells.Item($row,$col).Formula=$text;$col++};$row++
    }
    [void]$data.Range('A1:D5').AutoFilter(1,'<>South',1,'<>x')
    $data.Range('F1').Value2=1;$data.Range('F2').Value2=2;$data.Range('F3').Formula='=F1+F2'
    [void]$data.Scenarios().Add('Best',$data.Range('F1:F2'),[object[]](10,'text'),'a comment',$true,$false)
    $mac=$book.Excel4MacroSheets.Add();$mac.Name='Mac'
    $mac.Range('A1').Value2='Go';$mac.Range('A2').Formula='=IF(A5=1,GOTO(A3))';$mac.Range('A3').Formula='=RETURN()'
    [void]$book.Names.Add('Go','=Mac!$A$1',$true,2)
    $shapes=$s.Shapes
    $o=$shapes.AddTextbox(1,10,10,120,40);$o.Name='box';$o.TextFrame.Characters().Text="Hello w$([char]0xF6)rld bold";$o.TextFrame.Characters(7,5).Font.Bold=$true;$o.OnAction='Go'
    $o=$shapes.AddLine(110,80,10,120);$o.Name='line';$o.Line.EndArrowheadStyle=2
    $o=$shapes.AddShape(12,300,120,60,40);$o.Name='star'
    $o=$shapes.AddPicture($dot,0,1,300,10,50,50);$o.Name='pic'
    $o=$shapes.AddShape(1,400,10,30,30);$o.Name='g1';$o=$shapes.AddShape(9,440,20,30,30);$o.Name='g2'
    $o=$shapes.Range([string[]]('g1','g2')).Group();$o.Name='both'
    $k=0;foreach($t in 0,1,7,8,2,6,4){$o=$shapes.AddFormControl($t,10+$k*70,200,60,40);$o.Name="ctl$t";$k++
        if($t -eq 1){$o.ControlFormat.LinkedCell='$H$1'}
        if($t -eq 0){$o.OnAction='Go'}}
    $h=$s.ChartObjects().Add(10,260,210,160).Chart;$h.ChartType=51;$h.SetSourceData($data.Range('C1:D5'));$h.HasTitle=$true;$h.ChartTitle.Text='Sales'
    $h=$s.ChartObjects().Add(230,260,210,160).Chart;$h.ChartType=4
    while($h.SeriesCollection().Count){[void]$h.SeriesCollection(1).Delete()}
    $q=$h.SeriesCollection().NewSeries();$q.Values='={1,2,3}';$q.XValues='={"a","b","c"}'
    $h=$book.Charts.Add([Type]::Missing,$p);$h.Name='Chart tab';$h.ChartType=5;$h.SetSourceData($data.Range('C1:C5'))
    $t=$book.PivotCaches().Create(1,$data.Range('A1:D5'),1).CreatePivotTable($p.Range('A3'),'Sales',$true,1)
    $t.PivotFields('Item').Orientation=1;$t.PivotFields('Region').Orientation=3
    [void]$t.AddDataField($t.PivotFields('Units'),'N',-4157)
    $d=$book.DialogSheets.Add();$d.Name='Dlg'
    $o=$d.EditBoxes().Add(100,60,60,18);$o.Name='edit';$o.MultiLine=$true
    $book.RemovePersonalInformation=$true
    $book.SaveAs((Join-Path $out 'workbook-biff5-objects.xls'),39)
    Write-Output (Join-Path $out 'workbook-biff5-objects.xls')
} finally {
    Remove-Item -LiteralPath $dot -ErrorAction SilentlyContinue
    try{if($null -ne $book){$book.Close($false);[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)}}finally{
        if($null -ne $app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
        [GC]::Collect();[GC]::WaitForPendingFinalizers()
    }
}
