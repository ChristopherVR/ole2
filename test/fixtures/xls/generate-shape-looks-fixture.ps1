param([string]$OutputDirectory=$PSScriptRoot,[string]$Pdf='')
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-shape-looks-fixture.ps1
# workbook-shape-looks.xls: shapes with shadows, glow and soft edges, shapes filled with pictures and textures, and pictures with
# changed brightness, contrast and colours. -Pdf names a file for what Excel prints of it, from which the colours in the test come.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$app=$null
Add-Type -AssemblyName System.Drawing
$work=Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid());[void](New-Item -ItemType Directory $work)
function Picture($name,$width,$height,$dots,$colors){
    $bitmap=New-Object Drawing.Bitmap $width,$height;$g=[Drawing.Graphics]::FromImage($bitmap);$g.Clear([Drawing.Color]::Transparent)
    $n=$colors.Count;for($i=0;$i -lt $n;$i++){$b=New-Object Drawing.SolidBrush ([Drawing.ColorTranslator]::FromHtml($colors[$i]));$g.FillRectangle($b,[int]($i*$width/$n),0,[int]($width/$n),$height);$b.Dispose()}
    $g.Dispose();$bitmap.SetResolution($dots,$dots);$bitmap.Save("$work/$name.png",[Drawing.Imaging.ImageFormat]::Png);$bitmap.Dispose()
}
Picture 'bars' 32 16 96 @('#C81E1E','#1E78C8','#F0C850','#808080')
Picture 'tile' 24 12 144 @('#1450A0','#F0C850')
$bitmap=New-Object Drawing.Bitmap 16,16;$g=[Drawing.Graphics]::FromImage($bitmap);$g.Clear([Drawing.Color]::Transparent);$g.FillRectangle([Drawing.Brushes]::Crimson,0,0,8,16);$g.Dispose();$bitmap.Save("$work/half.png",[Drawing.Imaging.ImageFormat]::Png);$bitmap.Dispose()
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false;$app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Add(-4167);$book.Styles.Item('Normal').Font.Name='Arial';$book.Styles.Item('Normal').Font.Size=10
    $sheets=@($book.Worksheets.Item(1));$sheets+=$book.Worksheets.Add([Type]::Missing,$sheets[0]);$sheets+=$book.Worksheets.Add([Type]::Missing,$sheets[1])
    $i=0;foreach($name in 'Shadows','Fills','Pictures'){$sheets[$i].Name=$name;$i++}
    function Shape($sheet,$n,$type){$s=$sheets[$sheet].Shapes.AddShape($type,30+($n%4)*110,30+[Math]::Floor($n/4)*80,60,40);$s.Name="s$n";$s.Fill.ForeColor.RGB=0x66CCFF;$s.Line.ForeColor.RGB=0;$s.Line.Weight=1;$s}
    function Shade($s,$x,$y,$blur,$clear,$rgb){$w=$s.Shadow;$w.Visible=-1;$w.OffsetX=[single]$x;$w.OffsetY=[single]$y;$w.Blur=[single]$blur;$w.Transparency=[single]$clear;$w.ForeColor.RGB=$rgb}
    $s=Shape 0 0 1;Shade $s 8 6 0 0 0x0000FF
    $s=Shape 0 1 1;Shade $s 8 6 0 0.5 0x0000FF;$s.Fill.Transparency=0.5;$s.Line.Visible=0
    $s=Shape 0 2 1;Shade $s 8 6 6 0.4 0x800000
    $s=Shape 0 3 1;$s.Shadow.Type=3
    $s=Shape 0 4 1;$s.Shadow.Type=13;$s.Shadow.ForeColor.RGB=0x0000FF
    $s=Shape 0 5 1;$s.Fill.Visible=0;Shade $s 8 6 0 0 0x0000FF
    $s=Shape 0 6 1;Shade $s 8 0 0 0 0x0000FF;$s.Rotation=90
    $s=Shape 0 7 1;Shade $s 8 0 0 0 0x0000FF;$s.Rotation=90;$s.Shadow.RotateWithShape=-1
    $s=Shape 0 8 1;$s.Glow.Radius=8;$s.Glow.Color.RGB=0x00C000;$s.Glow.Transparency=0.4
    $s=Shape 0 9 1;$s.SoftEdge.Radius=5;$s.Line.Visible=0
    $s=Shape 1 0 1;$s.Fill.UserPicture("$work/bars.png")
    $s=Shape 1 1 1;$s.Fill.UserTextured("$work/tile.png")
    $s=Shape 1 2 1;$s.Fill.UserTextured("$work/tile.png");$s.Fill.TextureHorizontalScale=2;$s.Fill.TextureOffsetX=3
    $s=Shape 1 3 1;$s.Fill.UserPicture("$work/bars.png");$s.Fill.Transparency=0.5
    $s=Shape 1 4 1;$s.Fill.UserPicture("$work/bars.png");$s.Rotation=90
    $s=Shape 1 5 9;$s.Fill.UserPicture("$work/half.png");Shade $s 8 6 0 0 0x0000FF
    $n=0
    foreach($c in @(0.7,0.5,1),@(0.3,0.5,1),@(0.5,0.8,1),@(0.5,0.2,1),@(0.65,0.35,1),@(0.5,0.5,2),@(0.4,0.5,3),@(0.5,0.5,1)){
        $s=$sheets[2].Shapes.AddPicture("$work/bars.png",0,-1,30+($n%4)*110,30+[Math]::Floor($n/4)*80,64,32);$s.Name="p$n"
        $s.PictureFormat.ColorType=[int]$c[2];$s.PictureFormat.Brightness=[single]$c[0];$s.PictureFormat.Contrast=[single]$c[1];$n++
    }
    $s.PictureFormat.TransparentBackground=-1;$s.PictureFormat.TransparencyColor=0x1E1EC8
    [void]$sheets[0].Activate()
    $file=Join-Path $out 'workbook-shape-looks.xls';if(Test-Path $file){Remove-Item $file}
    $book.CheckCompatibility=$false;$book.RemovePersonalInformation=$true
    $book.SaveAs($file,56)
    if($Pdf){foreach($sheet in $sheets){$sheet.PageSetup.Zoom=$false;$sheet.PageSetup.FitToPagesWide=1;$sheet.PageSetup.FitToPagesTall=1};$book.ExportAsFixedFormat(0,[IO.Path]::GetFullPath($Pdf))}
    $book.Close($false)
} finally { if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)};Remove-Item -Recurse -Force $work }
