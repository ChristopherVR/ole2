param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-objects-fixture.ps1
# Pictures (also cropped, shared and grouped), embedded charts of the common types and a chart sheet.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$pictures=[IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../doc'))
$png=Join-Path $pictures 'objects-input-a.png';$jpg=Join-Path $pictures 'objects-input-b.jpg'
$app=$null;$book=$null
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false
    $app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Add(-4167)
    while($book.Worksheets.Count -lt 3){[void]$book.Worksheets.Add([Type]::Missing,$book.Worksheets.Item($book.Worksheets.Count))}
    $d=$book.Worksheets.Item(1);$d.Name='Data'
    $rows=@(@('Month','North','South'),@('Jan',10,4),@('Feb',14,9),@('Mar',7,12),@('Apr',18,6))
    foreach($r in 0..4){foreach($c in 0..2){$d.Cells.Item($r+1,$c+1).Formula=[string]$rows[$r][$c]}}
    $p=$book.Worksheets.Item(2);$p.Name='Pictures'
    $a=$p.Shapes.AddPicture($png,0,-1,60,30,120,80);$a.Name='First';$a.AlternativeText='Two colours 日本'
    $b=$p.Shapes.AddPicture($jpg,0,-1,260,30,100,60);$b.Name='Cropped';$b.PictureFormat.CropLeft=10;$b.PictureFormat.CropBottom=15;$b.Placement=1
    $c=$p.Shapes.AddPicture($png,0,-1,60,150,60,40);$c.Name='Same image';$c.Placement=3
    $x=$p.Shapes.AddPicture($jpg,0,-1,260,150,60,30);$x.Name='In group'
    $y=$p.Shapes.AddShape(1,340,150,40,30);$y.Name='Box'
    $p.Shapes.Range(@('In group','Box')).Group().Name='Group'
    [void]$p.Range('A20').AddComment('Next to pictures')
    $s=$book.Worksheets.Item(3);$s.Name='Charts'
    function Add-Chart([string]$name,[int]$type,[double]$left,[double]$top,[string[]]$columns){
        $o=$s.ChartObjects().Add($left,$top,240,170);$o.Name=$name;$ch=$o.Chart
        while($ch.SeriesCollection().Count){[void]$ch.SeriesCollection(1).Delete()}
        foreach($col in $columns){$e=$ch.SeriesCollection().NewSeries();$e.Name="=Data!`$$col`$1";$e.Values="=Data!`$$col`$2:`$$col`$5";$e.XValues='=Data!$A$2:$A$5'}
        [void][System.__ComObject].InvokeMember('ChartType','SetProperty',$null,$ch,@($type));return $ch
    }
    $k=Add-Chart 'Columns' 51 10 10 @('B','C')
    $k.HasTitle=$true;$k.ChartTitle.Text='Sales by month';$k.HasLegend=$true;$k.Legend.Position=-4107
    $k.Axes(1).HasTitle=$true;$k.Axes(1).AxisTitle.Text='Month';$k.Axes(2).HasTitle=$true;$k.Axes(2).AxisTitle.Text='Units'
    $k.Axes(2).MinimumScale=0;$k.Axes(2).MaximumScale=20;$k.Axes(2).MajorUnit=5;$k.Axes(2).TickLabels.NumberFormat='0.0'
    $k.SeriesCollection(1).Format.Fill.ForeColor.RGB=255
    $k=Add-Chart 'Stacked bars' 58 260 10 @('B','C');$k.HasTitle=$false;$k.HasLegend=$false
    $k=Add-Chart 'Lines' 65 510 10 @('B','C');$k.HasTitle=$false;$k.HasLegend=$true;$k.Legend.Position=-4152
    $k=Add-Chart 'Pie' 5 10 190 @('B');$k.HasTitle=$true;$k.ChartTitle.Text='Share';$k.HasLegend=$true
    $k=Add-Chart 'Scatter' -4169 260 190 @('C');$k.HasTitle=$false;$k.SeriesCollection(1).XValues='=Data!$B$2:$B$5'
    $k=Add-Chart 'Areas' 76 510 190 @('B','C');$k.HasTitle=$false
    $k=Add-Chart 'Mixed' 51 10 370 @('B','C');$k.HasTitle=$false;$k.SeriesCollection(2).ChartType=65;$k.SeriesCollection(2).AxisGroup=2
    $k=Add-Chart 'Doughnut' -4120 260 370 @('B');$k.HasTitle=$false
    $z=$book.Charts.Add([Type]::Missing,$s);$z.Name='Chart sheet';$z.ChartType=4;$z.SetSourceData($d.Range('A1:C5'))
    $z.HasTitle=$true;$z.ChartTitle.Text='Own tab'
    $d.Activate()
    $props=$book.BuiltinDocumentProperties
    foreach($entry in @(@('Author','Fixture Author'),@('Title','Owned objects fixture'),@('Company','Fixture Organization'))){
        $property=[System.__ComObject].InvokeMember('Item','GetProperty',$null,$props,@($entry[0]))
        [void][System.__ComObject].InvokeMember('Value','SetProperty',$null,$property,@($entry[1]))
    }
    $book.RemovePersonalInformation=$true;$book.CheckCompatibility=$false
    $book.SaveAs((Join-Path $out 'workbook-objects.xls'),56)
} finally {
    if($book){try{$book.Close($false)}catch{}}
    if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
    [GC]::Collect();[GC]::WaitForPendingFinalizers()
}
