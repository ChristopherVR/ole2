param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-chart-fill-pictures-fixture.ps1
# workbook-chart-fill-pictures.xls: plot areas filled with a GIF, TIFF, EMF and WMF picture, two of them as tiles.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$app=$null
Add-Type -AssemblyName System.Drawing
$work=Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid());[void](New-Item -ItemType Directory $work)
$bitmap=New-Object Drawing.Bitmap 48,32;$g=[Drawing.Graphics]::FromImage($bitmap);$g.Clear('LightYellow');$g.FillEllipse([Drawing.Brushes]::Teal,4,4,24,24);$g.FillRectangle([Drawing.Brushes]::OrangeRed,30,8,14,18);$g.Dispose()
$bitmap.Save("$work/p.gif",[Drawing.Imaging.ImageFormat]::Gif);$bitmap.Save("$work/p.tif",[Drawing.Imaging.ImageFormat]::Tiff)
$screen=[Drawing.Graphics]::FromImage($bitmap);$dc=$screen.GetHdc()
$meta=New-Object Drawing.Imaging.Metafile "$work/p.emf",$dc,([Drawing.Rectangle]::new(0,0,240,160)),([Drawing.Imaging.MetafileFrameUnit]::Pixel),([Drawing.Imaging.EmfType]::EmfOnly)
$screen.ReleaseHdc($dc);$g=[Drawing.Graphics]::FromImage($meta)
$g.FillRectangle([Drawing.Brushes]::Honeydew,0,0,240,160)
$pen=New-Object Drawing.Pen ([Drawing.Color]::Navy),4;$g.DrawRectangle($pen,10,10,60,40);$g.FillEllipse([Drawing.Brushes]::Crimson,90,10,60,40)
$g.DrawBezier($pen,10,100,60,60,100,150,150,90);$g.FillPie([Drawing.Brushes]::DarkOrange,165,10,60,60,30,250)
$g.DrawString('Sample',(New-Object Drawing.Font 'Arial',12),[Drawing.Brushes]::Black,20,120);$g.DrawImage($bitmap,100,115,48,32)
$g.TranslateTransform(120,80);$g.RotateTransform(30);$g.FillRectangle([Drawing.Brushes]::RoyalBlue,-10,-10,20,20);$g.Dispose();$meta.Dispose()
# A placeable metafile with an ellipse, polygon, hatched box, rounded box, pie, line and text, written record by record.
[IO.File]::WriteAllBytes("$work/p.wmf",[Convert]::FromBase64String('183GmgAAAAAAANwF6AP0AQAAAADRUAEACQAAA88AAAAHABwAAAAAAAQAAAADAQgABQAAAAsCAAAAAAUAAAAMAugD3AUHAAAA/AIAAODw/wAAAAgAAAD6AgUAAAAAAAAAAAAEAAAALQEAAAQAAAAtAQEABwAAABsE6APcBQAAAAAHAAAA/AIAAMgePAAAAAgAAAD6AgAAFAAAAAAAeAAEAAAALQECAAQAAAAtAQMABwAAABgEwgGKAjIAMgAMAAAAJAMEACADPAAUBTwAqgWQAYQDwgEHAAAA/AICAACCAAAEAAQAAAAtAQQABwAAABsEhAO8AiYCZAAHAAAA/AIAAPrIAAAAAAQAAAAtAQUACQAAABwGUABQAIQDeAUmAiADCwAAABoIWAJSA4QDsARSA3gFWALoAwoAAAAlAwMAZAD0AZABCAK8AuoBHAAAAPsCpv8AAAAAAACQAQAAAAAAAAAAQXJpYWwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAEAAAALQEGAAQAAAACAQEABQAAAAkCWgBaAAkAAAAhBQYAU2FtcGxltgOWAAMAAAAAAA=='))
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false;$app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Add(-4167);$sheet=$book.Worksheets.Item(1);$sheet.Name='Data'
    $rows=@(@('','A','B'),@('one','10','14'),@('two','22','9'),@('three','15','19'))
    for($r=0;$r -lt 4;$r++){for($c=0;$c -lt 3;$c++){$sheet.Cells.Item($r+1,$c+1).Formula=[string]$rows[$r][$c]}}
    $i=0
    foreach($name in 'gif','tif','emf','wmf','tilegif','tileemf'){
        $holder=$sheet.ChartObjects().Add(300*($i%4),80+230*[math]::Floor($i/4),280,210);$holder.Name=$name;$i++
        $chart=$holder.Chart;$chart.ChartType=51;$chart.SetSourceData($sheet.Range('A1:C4'));$chart.HasTitle=$true;$chart.ChartTitle.Text=$name
        $fill=$chart.PlotArea.Format.Fill;$file="$work/p.$($name -replace 'tile','')"
        if($name -match 'tile'){$fill.UserTextured($file)}else{$fill.UserPicture($file)}
    }
    $props=$book.BuiltinDocumentProperties
    foreach($entry in @(@('Author','Fixture Author'),@('Title','Chart picture fills'),@('Company','Fixture Organization'))){
        $property=[System.__ComObject].InvokeMember('Item','GetProperty',$null,$props,@($entry[0]))
        [void][System.__ComObject].InvokeMember('Value','SetProperty',$null,$property,@($entry[1]))
    }
    $book.RemovePersonalInformation=$true;$book.CheckCompatibility=$false
    $book.SaveAs((Join-Path $out 'workbook-chart-fill-pictures.xls'),56);$book.Close($false)
} finally {
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)} }
