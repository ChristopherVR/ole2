param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-chart-effects-fixture.ps1
# workbook-chart-effects.xls: charts with shadows, glow, soft edges, bevels, materials, lights and transparency.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$app=$null
function Set-Shadow($format,[single]$x,[single]$y,[single]$blur,[single]$clear){$s=$format.Shadow;$s.Visible=-1;$s.Style=2;$s.OffsetX=$x;$s.OffsetY=$y;$s.Blur=$blur;$s.Transparency=$clear;$s.ForeColor.RGB=0}
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false;$app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Add(-4167);$sheet=$book.Worksheets.Item(1);$sheet.Name='Data'
    $rows=@(@('','A','B'),@('one','10','14'),@('two','22','9'),@('three','15','19'))
    for($r=0;$r -lt 4;$r++){for($c=0;$c -lt 3;$c++){$sheet.Cells.Item($r+1,$c+1).Formula=[string]$rows[$r][$c]}}
    $kinds=[ordered]@{clear=51;shadow=51;glow=51;bevel=51;inner=51;line=4;title=51;fade=51;box=54;pie=-4102;marker=-4169}
    $i=0
    foreach($name in $kinds.Keys){
        $holder=$sheet.ChartObjects().Add(300*($i%4),80+230*[math]::Floor($i/4),280,210);$holder.Name=$name;$i++
        $chart=$holder.Chart;$chart.ChartType=51;$chart.SetSourceData($sheet.Range('A1:C4'));if($kinds[$name] -ne 51){$chart.ChartType=$kinds[$name]}
        $chart.HasTitle=$true;$chart.ChartTitle.Text=$name
        $a=$chart.SeriesCollection(1).Format;$b=if($chart.SeriesCollection().Count -gt 1){$chart.SeriesCollection(2).Format}
        switch($name){
            'clear'{$a.Fill.Visible=-1;$a.Fill.Solid();$a.Fill.ForeColor.RGB=255;$a.Fill.Transparency=0.5;$a.Line.Visible=-1;$a.Line.ForeColor.RGB=0;$a.Line.Transparency=0.4;$a.Line.Weight=3}
            'shadow'{Set-Shadow $a 3 4 6 0.4}
            'glow'{$a.Glow.Radius=8;$a.Glow.Color.ObjectThemeColor=6;$a.Glow.Transparency=0.25;$b.SoftEdge.Radius=5}
            'bevel'{$a.ThreeD.BevelTopType=3;$a.ThreeD.BevelTopInset=8;$a.ThreeD.BevelTopDepth=6;$b.ThreeD.BevelTopType=2;$b.ThreeD.PresetMaterial=7;$b.ThreeD.PresetLighting=20}
            'inner'{$s=$a.Shadow;$s.Visible=-1;$s.Style=1;$s.OffsetX=4;$s.OffsetY=4;$s.Blur=5;$s.ForeColor.RGB=0;$s.Transparency=0.3}
            'line'{Set-Shadow $a 3 3 2 0}
            'title'{$t=$chart.ChartTitle.Format;$t.Fill.Visible=-1;$t.Fill.ForeColor.RGB=0xccffff;Set-Shadow $t 3 3 4 0.5;$f=$t.TextFrame2.TextRange.Font;$f.Fill.ForeColor.RGB=0xff0000;$f.Fill.Transparency=0.4}
            'fade'{$a.Fill.TwoColorGradient(1,1);$a.Fill.ForeColor.RGB=255;$a.Fill.BackColor.RGB=0xffffff;$a.Fill.GradientStops.Item(2).Transparency=0.8}
            'box'{$a.ThreeD.PresetMaterial=7;$b.ThreeD.BevelTopType=3;Set-Shadow $a 6 6 4 0.3}
            'pie'{$a.ThreeD.BevelTopType=3;$a.ThreeD.BevelTopInset=12;$a.ThreeD.BevelTopDepth=12}
            'marker'{Set-Shadow $a 3 3 4 0.5}
        }
    }
    $props=$book.BuiltinDocumentProperties
    foreach($entry in @(@('Author','Fixture Author'),@('Title','Chart effects'),@('Company','Fixture Organization'))){
        $property=[System.__ComObject].InvokeMember('Item','GetProperty',$null,$props,@($entry[0]))
        [void][System.__ComObject].InvokeMember('Value','SetProperty',$null,$property,@($entry[1]))
    }
    $book.RemovePersonalInformation=$true;$book.CheckCompatibility=$false
    $book.SaveAs((Join-Path $out 'workbook-chart-effects.xls'),56);$book.Close($false)
} finally { if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)} }
