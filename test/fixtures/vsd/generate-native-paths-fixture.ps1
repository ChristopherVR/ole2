# Regenerates native-paths.vsd with a new invisible Visio: one shape for each kind of outline, each with
# user cells that ask for lengths, points and angles along it. Synthetic content only; bytes differ between runs.
param([Parameter(Mandatory)][string]$SavePath,[switch]$Show)
$ErrorActionPreference='Stop'
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
try{$app.Visible=$false;$app.EventsEnabled=$false;$app.AlertResponse=7
$doc=$app.Documents.Add('');$page=$doc.Pages.Item(1)
$shapes=[ordered]@{}
function Add-Row($s,[int]$tag,[string[]]$cells){$r=$s.AddRow(10,-2,$tag);for($i=0;$i -lt $cells.Count;$i++){$s.CellsSRC(10,$r,$i).FormulaU=$cells[$i]}}
function Reset-Path($name,$x,$y,$w,$h,[string]$fromX,[string]$fromY){
  $s=$page.DrawLine($x,$y,$x+$w,$y+$h);$s.OneD=0;$s.CellsU('Angle').FormulaU='0 deg';$s.CellsU('Width').FormulaU="$w in";$s.CellsU('Height').FormulaU="$h in";$s.CellsU('PinX').FormulaU="$x in";$s.CellsU('PinY').FormulaU="$y in"
  while($s.RowCount(10) -gt 2){[void]$s.DeleteRow(10,2)}
  $s.CellsSRC(10,1,0).FormulaU=$fromX;$s.CellsSRC(10,1,1).FormulaU=$fromY;$s.NameU=$name;$script:shapes[$name]=$s;return $s
}
$s=$page.DrawRectangle(1,1,3,2);$s.NameU='Box';$shapes['Box']=$s
$s=$page.DrawOval(1,3,3,4);$s.NameU='Oval';$shapes['Oval']=$s
$s=Reset-Path 'Lines' 2 6 2 1 'Width*0' 'Height*0';Add-Row $s 139 @('Width*0.5','Height*1');Add-Row $s 139 @('Width*1','Height*0.25')
$s=Reset-Path 'Arcs' 2 7 2 1 'Width*0' 'Height*0';Add-Row $s 140 @('Width*0.5','Height*0.5','0.25 in');Add-Row $s 140 @('Width*1','Height*0','-0.125 in');Add-Row $s 139 @('Width*1','Height*1')
$s=Reset-Path 'Elliptical' 6 2 2 1 'Width*0' 'Height*0.5';Add-Row $s 144 @('Width*1','Height*0.5','Width*0.5','Height*1','0 deg','2');Add-Row $s 144 @('Width*0','Height*0.5','Width*0.4','Height*0.1','20 deg','1.5')
$s=Reset-Path 'Poly' 6 4 2 1 'Width*0' 'Height*0';Add-Row $s 193 @('Width*1','Height*1','POLYLINE(0,0, 0.25,0.75, 0.5,0.25)');Add-Row $s 139 @('Width*1','Height*0')
$s=$page.DrawNURBS(3,0,[double[]]@(5,5,5.5,6.5,6.5,4.8,7,6),[double[]]@(0,0,0,0,1,1,1,1),[double[]]@(1,2,0.5,1));$s.NameU='Nurbs';$shapes['Nurbs']=$s
$s=$page.DrawBezier([double[]]@(1,8.2,1.5,9,2.5,7.6,3,8.4,3.3,9,3.9,8.8,4,8.2),3,0);$s.NameU='Bezier';$shapes['Bezier']=$s
$s=$page.DrawSpline([double[]]@(5,8,5.6,8.9,6.4,8.7,6.8,8.1,7.4,8.6),0.01,0);$s.NameU='Spline';$shapes['Spline']=$s
$s=Reset-Path 'Two moves' 2 9 2 1 'Width*0' 'Height*0';Add-Row $s 139 @('Width*0.5','Height*0');Add-Row $s 138 @('Width*0.5','Height*1');Add-Row $s 139 @('Width*1','Height*1')
$s=$page.DrawRectangle(5,9.5,7,10.5);$s.NameU='Hidden';$s.CellsSRC(10,0,2).FormulaU='TRUE';$shapes['Hidden']=$s
$s=Reset-Path 'Infinite' 7.5 7.5 1 1 'Width*0' 'Height*0';[void]$s.DeleteRow(10,1);Add-Row $s 141 @('Width*0','Height*0','Width*1','Height*1')
$s=$page.DrawRectangle(5,7,7,8);$s.NameU='Turned';$s.CellsU('Angle').FormulaU='30 deg';$s.CellsU('FlipX').FormulaU='TRUE';$shapes['Turned']=$s
$G='Geometry1.Path'
$list=@("PATHLENGTH($G)","PATHLENGTH($G,0)","PATHLENGTH($G,1)","PATHLENGTH($G,2)","PATHLENGTH($G,3)","PATHLENGTH($G,9)","SEGMENTCOUNT($G)",
"POINTALONGPATH($G,0)","POINTALONGPATH($G,0.1)","POINTALONGPATH($G,0.25)","POINTALONGPATH($G,0.5)","POINTALONGPATH($G,0.6)","POINTALONGPATH($G,0.9)","POINTALONGPATH($G,1)","POINTALONGPATH($G,1.25)","POINTALONGPATH($G,-0.25)","POINTALONGPATH($G,0.3,0.1 in)","POINTALONGPATH($G,0.7,-0.2 in)","POINTALONGPATH($G,0.4,0,2)","POINTALONGPATH($G,0.4,0.1 in,1)",
"PNTX(POINTALONGPATH($G,0.35))",
"ANGLEALONGPATH($G,0)","ANGLEALONGPATH($G,0.1)","ANGLEALONGPATH($G,0.25)","ANGLEALONGPATH($G,0.5)","ANGLEALONGPATH($G,0.75)","ANGLEALONGPATH($G,1)","ANGLEALONGPATH($G,1.5)","ANGLEALONGPATH($G,-0.5)","ANGLEALONGPATH($G,0.3,1)","ANGLEALONGPATH($G,0.3,2)",
"PATHSEGMENT($G,0)","PATHSEGMENT($G,0.1)","PATHSEGMENT($G,0.3)","PATHSEGMENT($G,0.6)","PATHSEGMENT($G,1)","PATHSEGMENT($G,2)","PATHSEGMENT($G,-1)",
"NEARESTPOINTONPATH($G,0 in,0 in)","NEARESTPOINTONPATH($G,Width*0.6,Height*0.6)","NEARESTPOINTONPATH($G,Width*0.3,Height*0.9)","NEARESTPOINTONPATH($G,3 in,0.4 in)","NEARESTPOINTONPATH($G,-1 in,2 in)","NEARESTPOINTONPATH($G,1 in,-1 in)",
"PATHLENGTH(Geometry2.Path)","PATHLENGTH(Width)","PATHLENGTH(Geometry1.X1)","BOUNDINGBOXRECT(0)","BOUNDINGBOXDIST(0)")
foreach($name in $shapes.Keys){$s=$shapes[$name];$n=0
  foreach($f in $list){$n++;$r=$s.AddNamedRow(242,"P$n",0);$c=$s.CellsU("User.P$n")
    try{$c.FormulaU=$f}catch{if($Show){"$name`t$f`tREFUSED $($_.Exception.Message.Trim())"};continue}
    if($Show){"$name`t$($c.FormulaU)`t$($c.ResultStr(''))`t$($c.ResultIU.ToString('R'))`t$($c.Units)`t$($c.Error)"}}}
$doc.Title='Owned path function fixture';$doc.Creator='Fixture Author';$doc.Company='Fixture Organization'
$doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($SavePath),0)
}catch{"line $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim()) => $($_.Exception.Message)"}
finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
