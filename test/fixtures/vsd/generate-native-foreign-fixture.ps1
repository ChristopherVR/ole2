# Regenerates native-foreign.vsd with a new invisible Visio: metafiles, bitmaps, a cropped picture and an embedded
# chart of Microsoft Graph, texts of shape data, named connection points, a control row with a tip, print setup, an
# event for an add-on, data of a program and a docked stencil. The stencil lies in the public folder meanwhile,
# so that its path in the drawing names no person.
# Synthetic content only; bytes differ between runs.
param([Parameter(Mandatory)][string]$SavePath,[string]$ProofPath)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
Add-Type -TypeDefinition 'using System;using System.Runtime.InteropServices;public static class OwnF{[DllImport("user32.dll")]public static extern uint GetWindowThreadProcessId(IntPtr h,out uint p);}'
$work=Join-Path $env:PUBLIC 'ole2-fixture';if(Test-Path $work){throw "$work exists"};[void](New-Item -ItemType Directory $work)
# An enhanced metafile with a rectangle and an ellipse.
$b=[Drawing.Bitmap]::new(1,1);$g=[Drawing.Graphics]::FromImage($b);$h=$g.GetHdc()
$m=[Drawing.Imaging.Metafile]::new("$work\part.emf",$h,[Drawing.Rectangle]::new(0,0,200,100),[Drawing.Imaging.MetafileFrameUnit]::Pixel,[Drawing.Imaging.EmfType]::EmfOnly,'Fixture')
$d=[Drawing.Graphics]::FromImage($m);$d.FillRectangle([Drawing.Brushes]::SteelBlue,0,0,200,100);$d.FillEllipse([Drawing.Brushes]::Gold,50,10,100,80);$d.Dispose();$m.Dispose();$g.ReleaseHdc($h);$g.Dispose()
# A placeable Windows metafile of 2 by 1 inch: map mode, window, a red brush and a rectangle.
$rec={param($f,$p)$w=[Collections.Generic.List[int]]::new();$n=3+$p.Count;$w.Add($n);$w.Add(0);$w.Add($f);foreach($x in $p){$w.Add($x)};,$w}
$body=@((& $rec 0x103 @(8)),(& $rec 0x20B @(0,0)),(& $rec 0x20C @(1000,2000)),(& $rec 0x2FC @(0,0x20DC,0x3C,0)),(& $rec 0x12D @(0)),(& $rec 0x41B @(900,1900,100,100)),(& $rec 0 @()))
$words=@(1,9,0x300,0,0,1,7,0,0)+@($body|ForEach-Object{$_});$words[3]=$words.Count
$head=@(0xCDD7,0x9AC6,0,0,0,2000,1000,1000,0,0);$x=0;foreach($w in $head){$x=$x -bxor $w};$head+=$x
[IO.File]::WriteAllBytes("$work\part.wmf",[byte[]]@(($head+$words)|ForEach-Object{$_ -band 255;$_ -shr 8}))
foreach($k in 'Bmp','Png'){$b=[Drawing.Bitmap]::new(8,4,[Drawing.Imaging.PixelFormat]::Format24bppRgb);for($i=0;$i -lt 32;$i++){$b.SetPixel($i%8,[Math]::Floor($i/8),[Drawing.Color]::FromArgb(($i*8),(255-$i*8),(($i*40)%256)))};$b.Save("$work\part.$($k.ToLower())",[Drawing.Imaging.ImageFormat]::$k);$b.Dispose()}
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null;$stencil=$null
try{$app.Visible=$false;$app.EventsEnabled=$false;$app.AlertResponse=7
[uint32]$q=0;[void][OwnF]::GetWindowThreadProcessId([IntPtr]$app.WindowHandle32,[ref]$q);if($ProofPath){"$q"|Set-Content $ProofPath}
$stencil=$app.Documents.Add('');$t=$stencil.Masters.Add();$t.NameU='Part';[void]$t.DrawRectangle(0,0,1,1);$stencil.Title='Owned stencil';$stencil.Creator='Fixture Author';$stencil.Company='Fixture Organization'
$stencil.Version=0xB0000;[void]$stencil.SaveAsEx("$work\part.vss",0);$stencil.Saved=$true;$stencil.Close();$stencil=$null
$doc=$app.Documents.Add('');$page=$doc.Pages.Item(1);$page.NameU='Pictures'
$at=1;foreach($k in 'emf','wmf','bmp','png'){$s=$page.Import("$work\part.$k");$s.NameU="Picture-$k";$s.CellsU('PinX').ResultIU=$at;$s.CellsU('PinY').ResultIU=9;"$k $($s.ID) foreign $($s.ForeignType) $($s.CellsU('Width').ResultIU) $($s.CellsU('Height').ResultIU)";$at+=2}
foreach($k in 'emf','png'){$s=$page.Import("$work\part.$k");$s.NameU="Cropped-$k";$s.CellsU('PinX').ResultIU=3;$s.CellsU('PinY').ResultIU=6
 $s.CellsU('Width').ResultIU=1;$s.CellsU('Height').ResultIU=0.5;$s.CellsU('ImgWidth').FormulaU='Width*2';$s.CellsU('ImgHeight').FormulaU='Height*3';$s.CellsU('ImgOffsetX').FormulaU='ImgWidth*-0.25';$s.CellsU('ImgOffsetY').FormulaU='-0.5 in'}
$s=$page.InsertObject('MSGraph.Chart.8',0x2000);$s.NameU='Chart';$s.CellsU('PinX').ResultIU=6;$s.CellsU('PinY').ResultIU=3;"object $($s.ID) foreign $($s.ForeignType) $($s.ProgID)"
$page=$doc.Pages.Add();$page.NameU='Settings'
$s=$page.DrawRectangle(1,1,3,2);$s.Data1='First data';$s.Data2='Second data';$s.Data3='Third data'
[void]$s.AddSection(7);[void]$s.AddNamedRow(7,'Left',185);$s.CellsU('Connections.Left.X').FormulaU='Width*0';$s.CellsU('Connections.Left.Y').FormulaU='Height*0.5'
$p=$page.PageSheet;$p.CellsU('PageLeftMargin').ResultIU=0.5;$p.CellsU('PageRightMargin').ResultIU=0.75;$p.CellsU('PageTopMargin').ResultIU=1;$p.CellsU('PageBottomMargin').ResultIU=1.25
$p.CellsU('ScaleX').ResultIU=0.8;$p.CellsU('ScaleY').ResultIU=0.8;$p.CellsU('PagesX').ResultIU=2;$p.CellsU('PagesY').ResultIU=3;$p.CellsU('CenterX').ResultIU=1;$p.CellsU('CenterY').ResultIU=1;$p.CellsU('PrintGrid').ResultIU=1;$p.CellsU('PrintPageOrientation').ResultIU=2
[void]$s.AddSection(9);[void]$s.AddNamedRow(9,'Tip',162);$s.CellsU('Controls.Tip.X').FormulaU='Width*0.25';$s.CellsU('Controls.Tip.Y').FormulaU='Height*0.75';"control $($s.RowType(9,0))"
$e=$doc.EventList.Add(2,1,'Fixture Add-on','/A=1');$e.Persistent=1
$doc.SolutionXMLElement('Fixture')='<SolutionXML Name="Fixture" xmlns:f="https://example.invalid/f"><f:Item Value="1"/></SolutionXML>'
$app.ActiveWindow.Page=$doc.Pages.Item(1)
$stencil=$app.Documents.OpenEx("$work\part.vss",4+2+8);"windows $($app.ActiveWindow.Windows.Count)"
$doc.Title='Owned picture, object and setting fixture';$doc.Creator='Fixture Author';$doc.Company='Fixture Organization'
$doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($SavePath),2)
'saved'
}catch{"line $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim()) => $($_.Exception.Message)"}
finally{if($stencil){$stencil.Saved=$true;$stencil.Close()};if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();Remove-Item -Recurse -Force $work;[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
