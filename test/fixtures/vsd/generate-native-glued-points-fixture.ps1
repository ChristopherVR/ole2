# Draws a connector between two shapes for each case of a list, in an own invisible Visio. The connector is glued to one
# connection point of each shape, which may lie inside the shape and have a direction, or to a whole shape. Each case of
# -ListPath (JSON) is [shape, shape, begins at the second, x, y]: the last two are the place to which the second shape is
# moved. A shape is ["r" or "e" or "d" for rectangle, ellipse or diamond, x, y, width, height, angle in degrees, point],
# with "FlipX" or "FlipY" as an eighth entry for one that is turned over,
# and a point is [share of the width, share of the height] or that with [direction x, direction y], or null for the whole
# shape. The place and the paths before and after go to -OutPath; -SavePath keeps the drawing before the moves.
param([Parameter(Mandatory)][string]$ListPath,[Parameter(Mandatory)][string]$OutPath,[Parameter(Mandatory)][string]$SavePath)
$ErrorActionPreference='Stop'
$inv=[Globalization.CultureInfo]::InvariantCulture
function T($v){([double]$v).ToString($inv)}
function Add-Shape($page,$d){
  $x,$y,$w,$h=$d[1..4]|ForEach-Object{[double]$_};$l=$x-$w/2;$r=$x+$w/2;$b=$y-$h/2;$t=$y+$h/2
  $s=switch($d[0]){'e'{$page.DrawOval($l,$b,$r,$t)} 'd'{$page.DrawPolyline([double[]]@($l,$y,$x,$t,$r,$y,$x,$b,$l,$y),8)} default{$page.DrawRectangle($l,$b,$r,$t)}}
  $p=$d[6]
  if($null -ne $p){
    [void]$s.AddSection(7);$n=$s.AddRow(7,-2,153);$s.CellsSRC(7,$n,0).FormulaU="Width*$(T $p[0])";$s.CellsSRC(7,$n,1).FormulaU="Height*$(T $p[1])"
    if($p.Count -gt 2){$s.CellsSRC(7,$n,2).FormulaU="$(T $p[2]) in";$s.CellsSRC(7,$n,3).FormulaU="$(T $p[3]) in"}
  }
  foreach($cell in 'FlipX','FlipY'){if("$($d[7])".Contains($cell)){$s.CellsU($cell).FormulaU='TRUE'}}
  if($d[5]){$s.CellsU('Angle').FormulaU="$(T $d[5]) deg"}
  $s
}
function Join-End($c,$end,$s,$d){$c.CellsU("${end}X").GlueTo($(if($null -ne $d[6]){$s.CellsSRC(7,0,0)}else{$s.CellsU('PinX')}))}
function Read-Path($c){
  $dx=$c.CellsU('PinX').ResultIU-$c.CellsU('LocPinX').ResultIU;$dy=$c.CellsU('PinY').ResultIU-$c.CellsU('LocPinY').ResultIU
  ,@(for($r=1;$r -lt $c.RowCount(10);$r++){,@([Math]::Round($c.CellsSRC(10,$r,0).ResultIU+$dx,5),[Math]::Round($c.CellsSRC(10,$r,1).ResultIU+$dy,5))})
}
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
try{
  $app.AlertResponse=7;$app.EventsEnabled=$false;$doc=$app.Documents.Add('');$cases=@()
  foreach($case in (Get-Content -Raw $ListPath|ConvertFrom-Json)){
    $page=if($cases.Count){$doc.Pages.Add()}else{$doc.Pages.Item(1)}
    $shapes=@((Add-Shape $page $case[0]),(Add-Shape $page $case[1]))
    $c=$page.Drop($app.ConnectorToolDataObject,1,1);$k=[int][bool]$case[2]
    Join-End $c 'Begin' $shapes[$k] $case[$k];Join-End $c 'End' $shapes[1-$k] $case[1-$k]
    $cases+=@{shape=$shapes[1];line=$c;to=@([double]$case[3],[double]$case[4]);before=(Read-Path $c)}
  }
  $doc.Title='Owned route fixture';$doc.Creator='Fixture Author';$doc.Company='Fixture Organization'
  $doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($SavePath),0)
  $rows=foreach($case in $cases){$case.shape.SetCenter($case.to[0],$case.to[1]);"`t"+(@($case.to,$case.before,(Read-Path $case.line))|ConvertTo-Json -Compress -Depth 5)}
  [IO.File]::WriteAllText([IO.Path]::GetFullPath($OutPath),"[`n"+($rows -join ",`n")+"`n]`n")
}finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
