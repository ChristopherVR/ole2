# Repeats line-jumps.json in an own invisible Visio. Each case is [page cells, places of squares, pairs that connectors
# join, move]: the connectors are drawn in turn, then the square move[0] goes to move[1], move[2]. The two results give
# the rows of every connector: a point, "a" for an arc with its bow, "m" for a gap.
param([Parameter(Mandatory)][string]$InputPath,[Parameter(Mandatory)][string]$OutputPath)
$ErrorActionPreference='Stop'
$inv=[cultureinfo]::InvariantCulture
$cases=Get-Content -Raw $InputPath|ConvertFrom-Json
function N($v){[Math]::Round($v,4).ToString($inv)}
function Rows($c){
  $rows=for($i=1;$i -lt $c.RowCount(10);$i++){
    $x=0.0;$y=0.0;$c.XYToPage($c.CellsSRC(10,$i,0).ResultIU,$c.CellsSRC(10,$i,1).ResultIU,[ref]$x,[ref]$y)
    $type=$c.RowType(10,$i);$at="$(N $x),$(N $y)"
    if($type -eq 140){"a$at,$(N $c.CellsSRC(10,$i,2).ResultIU)"}elseif($type -eq 139){$at}elseif($type -eq 138){if($i -eq 1){$at}else{"m$at"}}else{"t$type"}
  }
  $rows -join ' '
}
function Join-Shapes($a,$b){$c=$page.Drop($app.ConnectorToolDataObject,1,1);$c.CellsU('BeginX').GlueTo($a.CellsU('PinX'));$c.CellsU('EndX').GlueTo($b.CellsU('PinX'));$c}
function Square($x,$y){$page.DrawRectangle($x-0.5,$y-0.5,$x+0.5,$y+0.5)}
# Visio stops drawing the jumps of LineJumpCode 4 and 5 after some 1,100 new shapes, so it starts again before that.
$out=for($first=0;$first -lt $cases.Count;$first+=100){
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
try{
  $app.AlertResponse=7;$app.EventsEnabled=$false;$doc=$app.Documents.Add('');$page=$doc.Pages.Item(1)
  foreach($name in 'PageWidth','PageHeight'){$page.PageSheet.CellsU($name).FormulaU='20 in'}
  $names='LineJumpCode','LineJumpStyle','LineJumpFactorX','LineJumpFactorY','PageLineJumpDirX','PageLineJumpDirY'
  # The first connector of a session is not routed.
  $a=Square 3 3;$b=Square 6 6;foreach($s in (Join-Shapes $a $b),$a,$b){$s.Delete()}
  foreach($case in $cases[$first..([Math]::Min($first+99,$cases.Count-1))]){
    for($i=0;$i -lt 6;$i++){$page.PageSheet.CellsU($names[$i]).FormulaU=([double]$case[0][$i]).ToString($inv)}
    $squares=@($case[1]|ForEach-Object{Square ([double]$_[0]) ([double]$_[1])})
    $lines=@($case[2]|ForEach-Object{Join-Shapes $squares[$_[0]] $squares[$_[1]]})
    $before=@($lines|ForEach-Object{Rows $_})
    $squares[$case[3][0]].SetCenter([double]$case[3][1],[double]$case[3][2])
    ConvertTo-Json -Compress -Depth 5 @($case[0],$case[1],$case[2],$case[3],$before,@($lines|ForEach-Object{Rows $_}))
    foreach($s in $lines+$squares){$s.Delete()}
  }
}finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
}
[IO.File]::WriteAllText([IO.Path]::GetFullPath($OutputPath),"[`n$($out -join ",`n")`n]`n")
