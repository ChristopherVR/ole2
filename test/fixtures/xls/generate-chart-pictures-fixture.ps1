param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-chart-pictures-fixture.ps1
# workbook-chart-pictures.xls: a picture and a rectangle in a chart and in a chart sheet, which also has two check boxes.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$image=[IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../doc/objects-input-b.jpg'))
$app=$null;$book=$null
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false
    $app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Add(-4167);$sheet=$book.Worksheets.Item(1)
    1..3|ForEach-Object{$sheet.Cells.Item($_,1).Value2=$_*3}
    $embedded=$sheet.ChartObjects().Add(100,20,300,200).Chart
    $embedded.SetSourceData($sheet.Range('A1:A3'))
    $chart=$book.Charts.Add();$chart.SetSourceData($sheet.Range('A1:A3'))
    foreach($target in $embedded,$chart){
        [void]$target.Shapes.AddPicture($image,0,-1,120,30,60,40)
        $target.Shapes.AddShape(1,200,30,40,40).Name='Box'
    }
    [void]$chart.Shapes.AddFormControl(1,20,100,80,20)
    [void]$chart.CheckBoxes().Add(20,120,80,20)
    $book.BuiltinDocumentProperties.Item('Author').Value=''
    $book.CheckCompatibility=$false
    $book.SaveAs((Join-Path $out 'workbook-chart-pictures.xls'),56);$book.Close($false);$book=$null
} finally {
    if($book){$book.Close($false)}
    if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
}
