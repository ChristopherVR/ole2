param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-chart-lines-fixture.ps1
# workbook-chart-lines.xls: charts whose lines, texts and places only the parts of Excel 2007 and later state exactly.
# workbook-chart-lines.expected.json: plot areas, scales and colours that Excel shows for them.
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
$out=[IO.Path]::GetFullPath($OutputDirectory)
$shots=Join-Path ([IO.Path]::GetTempPath()) ('ole2-'+[guid]::NewGuid().ToString('N'));[void](New-Item -ItemType Directory $shots)
$app=$null
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false;$app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Add(-4167);$sheet=$book.Worksheets.Item(1);$sheet.Name='Data'
    $rows=@(@('','A','B'),@('one','10','14'),@('two','22','-9'),@('three','15','19'),@('four','6','11'))
    for($r=0;$r -lt 5;$r++){for($c=0;$c -lt 3;$c++){$sheet.Cells.Item($r+1,$c+1).Formula=[string]$rows[$r][$c]}}
    $kinds=[ordered]@{line=4;over=51;pie=5;ring=-4120;radar=-4151;outer=51;blocks=54;bars=60;disc=-4102}
    $i=0
    foreach($name in $kinds.Keys){
        $holder=$sheet.Shapes.AddChart2(-1,$kinds[$name],300*($i%3),100+230*[math]::Floor($i/3),288,216);$holder.Name=$name;$i++
        $chart=$holder.Chart;$chart.SetSourceData($sheet.Range($(if($name -in 'pie','ring','disc','radar'){'A1:B5'}else{'A1:C5'})),2)
        $chart.HasTitle=$false;$chart.HasLegend=$false
        if($name -eq 'line'){$chart.HasTitle=$true;$l=$chart.SeriesCollection(2).Format.Line;$l.ForeColor.RGB=0x2a7f13;$l.Weight=4.5;$l.DashStyle=4}
        if($name -eq 'over'){$chart.HasTitle=$true;$chart.ChartTitle.Text='over';$chart.ChartTitle.IncludeInLayout=$false;$chart.HasLegend=$true;$chart.Legend.Position=-4160;$chart.Legend.IncludeInLayout=$false}
        if($name -in 'pie','ring'){[void]$sheet.ChartObjects($name).Activate();$p=$chart.PlotArea;$p.Width=120;$p.Height=120;$p.Left=30;$p.Top=40}
        if($name -eq 'outer'){$p=$chart.PlotArea;$p.Position=-4114;$p.Left=60;$p.Top=50;$p.Width=170;$p.Height=120}
        if($name -in 'blocks','bars','disc'){$chart.SeriesCollection(1).Format.Fill.ForeColor.RGB=0x909090;$b=$chart.SeriesCollection(1).Format.ThreeD;$b.BevelTopType=3;$b.BevelTopInset=8;$b.BevelTopDepth=8}
    }
    $props=$book.BuiltinDocumentProperties
    foreach($entry in @(@('Author','Fixture Author'),@('Title','Chart lines'),@('Company','Fixture Organization'))){
        $property=[System.__ComObject].InvokeMember('Item','GetProperty',$null,$props,@($entry[0]))
        [void][System.__ComObject].InvokeMember('Value','SetProperty',$null,$property,@($entry[1]))
    }
    $book.RemovePersonalInformation=$true;$book.CheckCompatibility=$false
    $file=Join-Path $out 'workbook-chart-lines.xls'
    $book.SaveAs($file,56);$book.Close($false)
    # Excel shows a saved file in a few places in another way than the chart it was saved from.
    $book=$app.Workbooks.Open($file,0,$true);$sheet=$book.Worksheets.Item(1);$expected=[ordered]@{}
    foreach($name in $kinds.Keys){
        $holder=$sheet.ChartObjects($name);[void]$holder.Activate();$chart=$holder.Chart
        $area=$chart.PlotArea;$entry=[ordered]@{plot=@($area.InsideLeft,$area.InsideTop,$area.InsideWidth,$area.InsideHeight|ForEach-Object{[math]::Round($_,2)})}
        if($name -notin 'pie','ring','disc'){$axis=$chart.Axes(2);$entry.scale=@($axis.MinimumScale,$axis.MaximumScale,$axis.MajorUnit)}
        $shot=Join-Path $shots "$name.png";[void]$chart.Export($shot,'PNG');$image=[Drawing.Bitmap]::FromFile($shot);$k=$image.Width/288
        # Colours every 18 points, in rows.
        $entry.colors=@(for($y=18;$y -lt 216;$y+=18){(@(for($x=18;$x -lt 288;$x+=18){'{0:X6}' -f ($image.GetPixel($x*$k,$y*$k).ToArgb() -band 0xffffff)}) -join ' ')})
        $image.Dispose();$expected[$name]=$entry
    }
    $book.Close($false)
    [IO.File]::WriteAllText((Join-Path $out 'workbook-chart-lines.expected.json'),(($expected|ConvertTo-Json -Depth 5) -replace "`r`n","`n")+"`n")
} finally { if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)};Remove-Item -Recurse -Force $shots -Confirm:$false -ErrorAction Ignore }
