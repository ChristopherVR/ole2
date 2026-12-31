<#
.SYNOPSIS
Draws the EMF files here with GDI+, as plain EMF records.

.DESCRIPTION
The WMF files next to them are what src/utils/emf-to-wmf.ts made of them. They were accepted
after Windows drew both at 1000 pixels: 0.2 to 0.8 % of the pixels differ, at the edges only.
#>
param([string]$OutputDirectory = $PSScriptRoot)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$dir = $OutputDirectory
function New-Emf($name,$draw,$w=100,$h=100){ $b=New-Object Drawing.Bitmap 10,10; $g=[Drawing.Graphics]::FromImage($b); $c=$g.GetHdc(); $m=New-Object Drawing.Imaging.Metafile "$dir\$name.emf",$c,(New-Object Drawing.Rectangle 0,0,$w,$h),([Drawing.Imaging.MetafileFrameUnit]::Pixel),([Drawing.Imaging.EmfType]::EmfOnly); $q=[Drawing.Graphics]::FromImage($m); & $draw $q; $q.Dispose(); $m.Dispose(); $g.ReleaseHdc($c) }
$br = [Drawing.Brushes]
New-Emf 'shapes' { param($q) $q.FillRectangle($br::Yellow,0,0,100,100); $q.FillEllipse($br::Red,20,20,60,60); $q.DrawBezier((New-Object Drawing.Pen ([Drawing.Color]::Blue),6),5,90,30,10,70,10,95,90); $q.DrawArc([Drawing.Pens]::Black,10,10,50,30,20,200); $q.FillPie($br::Green,60,60,30,30,30,250); $q.DrawPie([Drawing.Pens]::Purple,5,50,30,40,-60,100) }
New-Emf 'text' { param($q) $q.DrawString("Ab é€",(New-Object Drawing.Font "Arial",14),$br::Black,3,3); $q.RotateTransform(30); $q.DrawString("turn",(New-Object Drawing.Font "Times New Roman",14,([Drawing.FontStyle]::Bold)),$br::Navy,40,10) }
New-Emf 'image' { param($q) $i=New-Object Drawing.Bitmap 20,20; for($x=0;$x -lt 20;$x++){for($y=0;$y -lt 20;$y++){ $i.SetPixel($x,$y,[Drawing.Color]::FromArgb(255,$x*12,$y*12,90)) }}; $q.DrawImage($i,10,10,60,40); $j=$i.Clone(); for($x=0;$x -lt 20;$x++){for($y=0;$y -lt 20;$y++){ $j.SetPixel($x,$y,[Drawing.Color]::FromArgb($x*12,200,$y*12,0)) }}; $q.DrawImage($j,20,55,60,40) }
New-Emf 'paths' { param($q) $p=New-Object Drawing.Drawing2D.GraphicsPath; $p.AddEllipse(10,10,80,80); $p.AddRectangle((New-Object Drawing.Rectangle 30,30,40,40)); $q.FillPath($br::Orange,$p); $d=New-Object Drawing.Pen ([Drawing.Color]::Black),2; $d.DashStyle=1; $q.DrawPath($d,$p); $q.SetClip((New-Object Drawing.Rectangle 0,0,50,50)); $q.FillRectangle($br::Lime,40,40,40,40); $q.ResetClip(); $q.FillRectangle((New-Object Drawing.Drawing2D.HatchBrush 3,([Drawing.Color]::Red),([Drawing.Color]::White)),70,5,25,20) }
New-Emf 'wide' { param($q) $q.PageUnit=6; $q.FillRectangle($br::Aqua,1,1,40,10); $q.DrawLine((New-Object Drawing.Pen ([Drawing.Color]::Red),1),0,0,45,12) } 200 60
New-Emf 'cutouts' { param($q) $p=New-Object Drawing.Drawing2D.GraphicsPath; $p.AddPolygon([Drawing.Point[]]@((New-Object Drawing.Point 50,2),(New-Object Drawing.Point 62,36),(New-Object Drawing.Point 98,38),(New-Object Drawing.Point 68,60),(New-Object Drawing.Point 80,97),(New-Object Drawing.Point 50,74),(New-Object Drawing.Point 20,97),(New-Object Drawing.Point 32,60),(New-Object Drawing.Point 2,38),(New-Object Drawing.Point 38,36))); $p.AddEllipse(43,43,14,14); $q.SetClip($p); $i=New-Object Drawing.Bitmap 20,20; for($x=0;$x -lt 20;$x++){for($y=0;$y -lt 20;$y++){ $i.SetPixel($x,$y,[Drawing.Color]::FromArgb(255,$x*12,$y*12,90)) }}; $q.DrawImage($i,0,0,100,60); $q.DrawEllipse((New-Object Drawing.Pen ([Drawing.Color]::Red),6),15,15,70,70); $q.DrawLine([Drawing.Pens]::Black,0,90,100,30); $q.DrawString("Cut out",(New-Object Drawing.Font "Arial",18),$br::Navy,2,58) }
