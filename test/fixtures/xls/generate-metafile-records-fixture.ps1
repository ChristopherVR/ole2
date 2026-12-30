param([string]$OutputDirectory=$PSScriptRoot,[string]$Pictures='')
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-metafile-records-fixture.ps1
# workbook-metafile-records.xls: plot areas filled with metafiles that hold raster operations, clip regions, colour tables and EMF+
# records. -Pictures names an existing folder for what Excel shows of each on screen, from which the colours in the test come.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$app=$null
Add-Type -AssemblyName System.Drawing
Add-Type -TypeDefinition @'
using System; using System.Runtime.InteropServices;
public static class Gdi {
  const string D="gdi32.dll";
  [DllImport(D)] public static extern bool Rectangle(IntPtr h,int a,int b,int c,int d);
  [DllImport(D)] public static extern bool Ellipse(IntPtr h,int a,int b,int c,int d);
  [DllImport(D)] public static extern IntPtr CreateSolidBrush(uint c);
  [DllImport(D)] public static extern IntPtr GetStockObject(int i);
  [DllImport(D)] public static extern IntPtr SelectObject(IntPtr h,IntPtr o);
  [DllImport(D)] public static extern int SetROP2(IntPtr h,int m);
  [DllImport(D)] public static extern bool PatBlt(IntPtr h,int x,int y,int w,int a,uint op);
  [DllImport(D)] public static extern int StretchDIBits(IntPtr h,int x,int y,int w,int a,int sx,int sy,int sw,int sh,byte[] bits,byte[] head,uint use,uint op);
  [DllImport(D)] public static extern IntPtr CreateEllipticRgn(int a,int b,int c,int d);
  [DllImport(D)] public static extern int ExtSelectClipRgn(IntPtr h,IntPtr r,int m);
  [DllImport(D)] public static extern bool FillRgn(IntPtr h,IntPtr r,IntPtr b);
  [DllImport(D)] public static extern bool BeginPath(IntPtr h);
  [DllImport(D)] public static extern bool EndPath(IntPtr h);
  [DllImport(D)] public static extern bool SelectClipPath(IntPtr h,int m);
  [DllImport(D)] public static extern int ExcludeClipRect(IntPtr h,int a,int b,int c,int d);
  [DllImport(D)] public static extern int SaveDC(IntPtr h);
  [DllImport(D)] public static extern bool RestoreDC(IntPtr h,int n);
  [DllImport(D)] public static extern IntPtr CreatePalette(byte[] p);
  [DllImport(D)] public static extern IntPtr SelectPalette(IntPtr h,IntPtr p,bool b);
}
'@
$work=Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid());[void](New-Item -ItemType Directory $work)
$small=New-Object Drawing.Bitmap 16,8;$g=[Drawing.Graphics]::FromImage($small);$g.Clear([Drawing.Color]::Transparent);$g.FillRectangle([Drawing.Brushes]::Gold,8,0,8,8);$g.Dispose()
$screen=[Drawing.Graphics]::FromImage($small)
function Meta($name,$type,$body){
    $dc=$screen.GetHdc();$meta=New-Object Drawing.Imaging.Metafile "$work/$name.emf",$dc,([Drawing.Rectangle]::new(0,0,240,160)),([Drawing.Imaging.MetafileFrameUnit]::Pixel),([Drawing.Imaging.EmfType]::$type)
    $screen.ReleaseHdc($dc);$g=[Drawing.Graphics]::FromImage($meta);& $body $g;$g.Dispose();$meta.Dispose()
}
function Brush($h,[uint32]$rgb){[void][Gdi]::SelectObject($h,[Gdi]::CreateSolidBrush($rgb))}
function Head($width,$height,$depth,$method,$colors,$size=0){[byte[]](@(40,$width,$height)|%{[BitConverter]::GetBytes([int]$_)})+[BitConverter]::GetBytes([int16]1)+[BitConverter]::GetBytes([int16]$depth)+[byte[]](@($method,$size,0,0,$colors,0)|%{[BitConverter]::GetBytes([int]$_)})}
# Four bars, each two dots wide: red, blue, black, white.
[byte[]]$bars=@(30,30,200,30,30,200,200,120,30,200,120,30,0,0,0,0,0,0,255,255,255,255,255,255)
# Upper half white and lower half yellow below six pictures and six brushes with operations; the last column of each is on nothing.
Meta 'operations' EmfOnly {param($g) $h=$g.GetHdc();[void][Gdi]::SelectObject($h,[Gdi]::GetStockObject(8))
    Brush $h 0xFFFFFF;[void][Gdi]::Rectangle($h,0,0,201,81);Brush $h 0x64C8FF;[void][Gdi]::Rectangle($h,0,80,201,161)
    $i=0;foreach($op in 0xEE0086,0x8800C6,0x660046,0x440328,0xC000CA,0x8800C6){Brush $h 0x28A0C8;[void][Gdi]::StretchDIBits($h,4+40*$i,20,32,50,0,0,8,1,$bars,(Head 8 1 24 0 0),0,$op);[void][Gdi]::StretchDIBits($h,4+40*$i,85,32,20,0,0,8,1,$bars,(Head 8 1 24 0 0),0,$op);$i++}
    $i=0;foreach($op in 0x5A0049,0xA000C9,0x550009,0xFA0089,0xF00021,0xA000C9){[void][Gdi]::PatBlt($h,4+40*$i,110,32,20,$op);$i++}
    $i=0;foreach($op in 7,9,15,6,10,7){[void][Gdi]::SetROP2($h,$op);Brush $h 0x285AE6;[void][Gdi]::Rectangle($h,4+40*$i,135,37+40*$i,156);$i++}
    $g.ReleaseHdc($h)}
# Two circles beside each other, joined by the five modes of paths and of regions; then a circle with a hole.
Meta 'regions' EmfOnly {param($g) $h=$g.GetHdc();[void][Gdi]::SelectObject($h,[Gdi]::GetStockObject(8));Brush $h 0x3C14DC
    foreach($row in 0,1){foreach($mode in 1..5){$x=($mode-1)*48;$y=$row*50;[void][Gdi]::SaveDC($h)
        foreach($step in 0,1){$a=@(($x+4+14*$step),($y+5),($x+32+14*$step),($y+45));$m=@(5,$mode)[$step]
            if($row){[void][Gdi]::ExtSelectClipRgn($h,[Gdi]::CreateEllipticRgn($a[0],$a[1],$a[2],$a[3]),$m)}else{[void][Gdi]::BeginPath($h);[void][Gdi]::Ellipse($h,$a[0],$a[1],$a[2],$a[3]);[void][Gdi]::EndPath($h);[void][Gdi]::SelectClipPath($h,$m)}}
        [void][Gdi]::Rectangle($h,$x,$y,$x+48,$y+50);[void][Gdi]::RestoreDC($h,-1)}}
    [void][Gdi]::ExcludeClipRect($h,20,115,40,145);[void][Gdi]::Ellipse($h,4,105,56,156);[void][Gdi]::FillRgn($h,[Gdi]::CreateEllipticRgn(100,105,150,155),[Gdi]::CreateSolidBrush(0x808000))
    $g.ReleaseHdc($h)}
# A palette of four colours: pictures with places in it, with run lengths, and brushes that name a colour of it.
Meta 'tables' EmfOnly {param($g) $h=$g.GetHdc();[void][Gdi]::SelectObject($h,[Gdi]::GetStockObject(8))
    [byte[]]$rgb=@(200,30,30,0,30,120,200,0,240,200,80,0,10,90,20,0)
    [void][Gdi]::SelectPalette($h,[Gdi]::CreatePalette([byte[]](0,3,4,0)+$rgb),$false)
    [byte[]]$table=@(30,30,200,0,200,120,30,0,80,200,240,0,20,90,10,0)
    [void][Gdi]::StretchDIBits($h,10,10,80,60,0,0,8,2,[byte[]](0,0,1,1,2,2,3,3,0,0,1,1,2,2,3,3),((Head 8 2 8 0 4)+[byte[]](3,0,2,0,1,0,0,0)),1,0xCC0020)
    [void][Gdi]::StretchDIBits($h,120,10,80,60,0,0,8,2,[byte[]](4,1,0,4,3,2,1,0,0,0,8,2,0,0,0,1),((Head 8 2 8 1 4 16)+$table),0,0xCC0020)
    Brush $h 0x01000001;[void][Gdi]::Rectangle($h,10,90,70,150);Brush $h 0x02A02878;[void][Gdi]::Rectangle($h,90,90,150,150)
    $g.ReleaseHdc($h)}
# Both kinds of records; those of the first kind only come close to see-through colours.
Meta 'plus' EmfPlusDual {param($g) $c=[Drawing.Color];$g.SmoothingMode='AntiAlias'
    $g.FillRectangle([Drawing.Brushes]::Khaki,0,0,240,50);$g.FillRectangle((New-Object Drawing.SolidBrush ($c::FromArgb(128,200,0,0))),10,20,50,60)
    $b=New-Object Drawing.Drawing2D.LinearGradientBrush ([Drawing.Rectangle]::new(80,10,60,60)),($c::Navy),($c::Orange),0;$g.FillRectangle($b,80,10,60,60)
    $p=New-Object Drawing.Drawing2D.GraphicsPath;$p.AddEllipse(160,10,60,60);$b=New-Object Drawing.Drawing2D.PathGradientBrush $p;$b.CenterColor=$c::White;$b.SurroundColors=@($c::DarkGreen);$g.FillPath($b,$p)
    $s=$g.Save();$p=New-Object Drawing.Drawing2D.GraphicsPath;$p.AddEllipse(10,90,60,40);$g.SetClip($p);$g.ExcludeClip([Drawing.Rectangle]::new(30,100,20,20));$g.Clear($c::Teal);$g.Restore($s)
    $g.TranslateTransform(110,110);$g.RotateTransform(30);$g.FillRectangle([Drawing.Brushes]::Crimson,-20,-10,40,20);$g.DrawImage($small,-8,-4,16,8);$g.ResetTransform()
    $pen=New-Object Drawing.Pen ($c::Black),3;$pen.EndCap='ArrowAnchor';$g.DrawLine($pen,150,130,220,90)
    $pen=New-Object Drawing.Pen ($c::Purple),2;$pen.DashStyle='Dash';$g.DrawRectangle($pen,150,95,30,20)
    $g.DrawString('Plus',(New-Object Drawing.Font 'Arial',12),[Drawing.Brushes]::DarkRed,10,135)}
$screen.Dispose()
$names='operations','regions','tables','plus'
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false;$app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Add(-4167);$sheet=$book.Worksheets.Item(1);$sheet.Name='Data'
    if($Pictures){foreach($name in $names){$holder=$sheet.ChartObjects().Add(10,10,360,240);$area=$holder.Chart.ChartArea.Format;$area.Line.Visible=0;$area.Fill.UserPicture("$work/$name.emf");[void]$holder.Chart.Export((Join-Path ([IO.Path]::GetFullPath($Pictures)) "$name.png"),'PNG');[void]$holder.Delete()}}
    $rows=@(@('','A','B'),@('one','10','14'),@('two','22','9'),@('three','15','19'))
    for($r=0;$r -lt 4;$r++){for($c=0;$c -lt 3;$c++){$sheet.Cells.Item($r+1,$c+1).Formula=[string]$rows[$r][$c]}}
    $i=0
    foreach($name in $names){
        $holder=$sheet.ChartObjects().Add(300*($i%2),80+230*[math]::Floor($i/2),280,210);$holder.Name=$name;$i++
        $chart=$holder.Chart;$chart.ChartType=51;$chart.SetSourceData($sheet.Range('A1:C4'));$chart.HasTitle=$true;$chart.ChartTitle.Text=$name
        $chart.PlotArea.Format.Fill.UserPicture("$work/$name.emf")
    }
    $props=$book.BuiltinDocumentProperties
    foreach($entry in @(@('Author','Fixture Author'),@('Title','Metafile records'),@('Company','Fixture Organization'))){
        $property=[System.__ComObject].InvokeMember('Item','GetProperty',$null,$props,@($entry[0]))
        [void][System.__ComObject].InvokeMember('Value','SetProperty',$null,$property,@($entry[1]))
    }
    $book.RemovePersonalInformation=$true;$book.CheckCompatibility=$false
    $book.SaveAs((Join-Path $out 'workbook-metafile-records.xls'),56);$book.Close($false)
} finally {
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)} }
