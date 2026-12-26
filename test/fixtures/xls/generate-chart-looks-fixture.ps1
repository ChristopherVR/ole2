param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-chart-looks-fixture.ps1
# workbook-chart-looks.xls: chart sheets with gradient, pattern and picture fills, labels, a title and a plot
# area moved by hand, a 3-D view in perspective, and a deleted axis next to one without a line.
# workbook-chart-looks.json: where Excel put their parts, in points from the corner of the chart area.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$image=Join-Path ([IO.Path]::GetTempPath()) "ole2-chart-looks-$PID.png"
Add-Type -AssemblyName System.Drawing
Add-Type -Namespace Looks -Name Native -MemberDefinition '[DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(System.IntPtr window, out int id);'
$app=$null;$book=$null
try {
    $bitmap=New-Object Drawing.Bitmap 16,16
    for($x=0;$x -lt 16;$x++){for($y=0;$y -lt 16;$y++){$bitmap.SetPixel($x,$y,[Drawing.Color]::FromArgb($x*16,$y*16,120))}}
    $bitmap.Save($image);$bitmap.Dispose()
    $app=New-Object -ComObject Excel.Application
    if($env:OFFICE_PIDS){$id=0;[void][Looks.Native]::GetWindowThreadProcessId([IntPtr]$app.Hwnd,[ref]$id);Add-Content $env:OFFICE_PIDS $id}
    $app.Visible=$false;$app.DisplayAlerts=$false
    $app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Add(-4167);$sheet=$book.Worksheets.Item(1);$sheet.Name='Data'
    $rows=@('','One','Two','Three'),@('Cat 1',12,30,22),@('Cat 2',25,14,31),@('Cat 3',40,22,18),@('Cat 4',18,35,27)
    for($r=0;$r -lt 5;$r++){for($c=0;$c -lt 4;$c++){if($r -and $c){$sheet.Cells.Item($r+1,$c+1).Value2=[double]$rows[$r][$c]}else{$sheet.Cells.Item($r+1,$c+1).Value2=[string]$rows[$r][$c]}}}
    $places=[ordered]@{}
    function Add-Look($name,$type,$columns,[scriptblock]$edit){
        $chart=$book.Charts.Add([Type]::Missing,$book.Sheets.Item($book.Sheets.Count));$chart.Name=$name
        $chart.ChartType=$type
        $chart.SetSourceData($sheet.Range($sheet.Cells.Item(1,1),$sheet.Cells.Item(5,$columns+1)),2)
        . $edit
        $round={param($part,$names)@($names|ForEach-Object{[Math]::Round($part.$_,1)})}
        $place=[ordered]@{area=& $round $chart.ChartArea @('Width','Height');plot=& $round $chart.PlotArea @('InsideLeft','InsideTop','InsideWidth','InsideHeight')}
        if($chart.HasLegend){$place.legend=& $round $chart.Legend @('Left','Top','Width','Height')}
        if($chart.HasTitle){$place.title=& $round $chart.ChartTitle @('Left','Top','Width','Height')}
        $series=$chart.SeriesCollection(1)
        if($series.HasDataLabels){$place.labels=@(1..4|ForEach-Object{,(& $round $series.Points($_).DataLabel @('Left','Top','Width','Height'))})}
        $places[$name]=$place
    }
    Add-Look 'Gradient' 51 2 {
        $chart.HasTitle=$true;$chart.ChartTitle.Text='A chart title'
        $fill=$chart.SeriesCollection(1).Format.Fill;$fill.TwoColorGradient(1,1);$fill.ForeColor.RGB=255;$fill.BackColor.RGB=0xFFFF
    }
    Add-Look 'Pattern' 51 2 {
        $fill=$chart.SeriesCollection(1).Format.Fill;$fill.Patterned(22);$fill.ForeColor.RGB=255
        $chart.SeriesCollection(2).Format.Fill.UserPicture($image)
        $chart.PlotArea.Format.Fill.UserTextured($image)
    }
    Add-Look 'Moved' 51 2 {
        $chart.HasTitle=$true;$chart.ChartTitle.Text='Moved';$chart.ChartTitle.Left=30;$chart.ChartTitle.Top=20
        $chart.PlotArea.InsideLeft=150;$chart.PlotArea.InsideTop=90;$chart.PlotArea.InsideWidth=300;$chart.PlotArea.InsideHeight=200
        $chart.Legend.Left=480;$chart.Legend.Top=40
        $series=$chart.SeriesCollection(1);$series.HasDataLabels=$true
        $label=$series.Points(2).DataLabel;$label.Left=$label.Left+40;$label.Top=$label.Top-30
    }
    Add-Look 'Pie' 5 1 {
        $series=$chart.SeriesCollection(1);$series.HasDataLabels=$true
        $label=$series.Points(2).DataLabel;$label.Left=$label.Left+60;$label.Top=$label.Top-40
    }
    Add-Look 'Solid' (-4100) 3 {$chart.RightAngleAxes=$false;$chart.Rotation=40;$chart.Elevation=25;$chart.Perspective=90}
    Add-Look 'Axes' 51 2 {$chart.Axes(1).Format.Line.Visible=0;$chart.HasAxis(2)=$false}
    $book.RemovePersonalInformation=$true
    $book.CheckCompatibility=$false
    $book.SaveAs((Join-Path $out 'workbook-chart-looks.xls'),56);$book.Close($false);$book=$null
    [IO.File]::WriteAllText((Join-Path $out 'workbook-chart-looks.json'),(($places|ConvertTo-Json -Depth 5)+"`n").Replace("`r`n","`n"))
} finally {
    if($book){$book.Close($false)}
    if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
    if(Test-Path $image){Remove-Item $image}
}
