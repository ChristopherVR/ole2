param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-shape-effects-fixture.ps1
# workbook-shape-effects.xls: shapes with effects that only the copy in the format of .xlsx holds.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$app=$null;$book=$null
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false
    $app.AutomationSecurity=3;$app.EnableEvents=$false
    while(-not $app.Ready){Start-Sleep -Milliseconds 200}
    $book=$app.Workbooks.Add()
    $book.Author='Fixture Author';$book.Title='Owned shape effects fixture'
    $sheet=$book.Worksheets.Item(1);$sheet.Name='Effects'
    1..5|ForEach-Object{$sheet.Cells.Item($_,12)=$_}
    $script:n=0
    function Add-Box([string]$name,[int]$type=1){
        $shape=$sheet.Shapes.AddShape($type,20+($script:n%4)*130,20+[Math]::Floor($script:n/4)*90,100,60);$script:n++
        $shape.Name=$name;$shape
    }
    $shape=Add-Box 'glow';$shape.Glow.Radius=12
    $shape=Add-Box 'soft';$shape.SoftEdge.Radius=8;$shape.Placement=2
    $shape=Add-Box 'mirror' 5;$shape.Reflection.Type=5
    $shape=Add-Box 'bevel';$shape.ThreeD.BevelTopType=3
    $shape=Add-Box 'text';$shape.Glow.Radius=6;$shape.TextFrame2.TextRange.Text='Hello world';$shape.TextFrame2.TextRange.Font.Glow.Radius=5
    $shape=Add-Box 'one';$shape.Glow.Radius=9
    $shape=Add-Box 'two';$shape.Glow.Radius=9
    $group=$sheet.Shapes.Range(@('one','two')).Group();$group.Name='pair'
    $build=$sheet.Shapes.BuildFreeform(0,430,120);$build.AddNodes(0,0,500,130);$build.AddNodes(0,0,470,170);$build.AddNodes(0,0,430,120)
    $shape=$build.ConvertToShape();$shape.Name='free';$shape.Glow.Radius=7
    $shape=$sheet.Shapes.AddConnector(2,120,50,280,50);$shape.Name='link';$shape.Glow.Radius=4
    $shape.ConnectorFormat.BeginConnect($sheet.Shapes.Item('glow'),4);$shape.ConnectorFormat.EndConnect($sheet.Shapes.Item('mirror'),2)
    $holder=$sheet.ChartObjects().Add(20,220,300,180);$holder.Chart.ChartType=51;$holder.Chart.SetSourceData($sheet.Range('L1:L5'))
    $shape=$holder.Chart.Shapes.AddShape(1,50,40,90,40);$shape.Name='inside';$shape.Glow.Radius=8;$shape.TextFrame2.TextRange.Text='In chart'
    $book.RemovePersonalInformation=$true;$book.CheckCompatibility=$false
    $path=Join-Path $out 'workbook-shape-effects.xls'
    $book.SaveAs($path,56)
} finally {
    if($book){$book.Close($false)}
    if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
}
