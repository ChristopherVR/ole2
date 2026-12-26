# Repeats the edits of passing-shapes.json in an own invisible Visio and writes the paths that it chose. Each case is
# [kind, first, second, third, place, before, after]: a connector joins the first two shapes (x, y, width, height), then
# the third, which connectors avoid, comes to its new place, goes, or changes. The paths are given without line jumps.
param([Parameter(Mandatory)][string]$InputPath,[Parameter(Mandatory)][string]$OutputPath)
$ErrorActionPreference='Stop'
$inv=[cultureinfo]::InvariantCulture
$cases=Get-Content -Raw $InputPath|ConvertFrom-Json
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
function Same($a,$b){[Math]::Abs($a-$b) -lt 1e-5}
function Path($c){
  $p=@(for($i=1;$i -lt $c.RowCount(10);$i++){$x=0.0;$y=0.0;$c.XYToPage($c.CellsSRC(10,$i,0).ResultIU,$c.CellsSRC(10,$i,1).ResultIU,[ref]$x,[ref]$y);,@($x,$y)})
  $kept=for($i=0;$i -lt $p.Count;$i++){
    if($i -and $i -lt $p.Count-1 -and (((Same $p[$i-1][0] $p[$i][0]) -and (Same $p[$i][0] $p[$i+1][0])) -or ((Same $p[$i-1][1] $p[$i][1]) -and (Same $p[$i][1] $p[$i+1][1])))){continue}
    "$([Math]::Round($p[$i][0],4).ToString($inv)),$([Math]::Round($p[$i][1],4).ToString($inv))"
  }
  $kept -join ' '
}
function Rect($p){$page.DrawRectangle($p[0]-$p[2]/2,$p[1]-$p[3]/2,$p[0]+$p[2]/2,$p[1]+$p[3]/2)}
function Join-Shapes($a,$b){$c=$page.Drop($app.ConnectorToolDataObject,1,1);$c.CellsU('BeginX').GlueTo($a.CellsU('PinX'));$c.CellsU('EndX').GlueTo($b.CellsU('PinX'));$c}
try{
  $app.AlertResponse=7;$app.EventsEnabled=$false;$doc=$app.Documents.Add('');$page=$doc.Pages.Item(1)
  foreach($name in 'PageWidth','PageHeight'){$page.PageSheet.CellsU($name).FormulaU='20 in'}
  $master=$doc.Masters.Add();$master.DrawRectangle(0,0,1,1).CellsU('ObjType').FormulaU='1'
  # The first connector of a session is not routed.
  $a=Rect @(3,3,1,1);$b=Rect @(6,6,1,1);foreach($s in (Join-Shapes $a $b),$a,$b){$s.Delete()}
  $rows=foreach($case in $cases){
    $kind=$case[0];$one,$two,$three,$to=$case[1..4]|ForEach-Object{,[double[]]$_};$a=Rect $one;$b=Rect $two;$c=$null;$others=@()
    if($kind -ne 'instance'){
      $c=if($kind -eq 'ellipse'){$page.DrawOval($three[0]-$three[2]/2,$three[1]-$three[3]/2,$three[0]+$three[2]/2,$three[1]+$three[3]/2)}else{Rect $three}
      if($kind -eq 'turned'){$c.CellsU('Angle').FormulaU='90 deg'}
      if($kind -eq 'joined'){$d=Rect @(17,10,1,1);$others=@((Join-Shapes $c $d),$d)}
      elseif($kind -eq 'shared'){$others=@(Join-Shapes $c $a)}
      elseif($kind -notin 'join','plain'){$c.CellsU('ObjType').FormulaU='1'}
    }
    $line=Join-Shapes $a $b;$before=Path $line
    switch($kind){
      'instance'{$c=$page.Drop($master,$to[0],$to[1])}
      'delete'{$c.Delete();$c=$null}
      'copy'{$others=@($c.Duplicate())}
      'wider'{$c.CellsU('Width').ResultIU=2*$three[2]}
      'join'{$d=Rect @(17,10,1,1);$others=@((Join-Shapes $c $d),$d)}
      default{$c.SetCenter($to[0],$to[1])}
    }
    ConvertTo-Json -Compress -EscapeHandling Default @($case[0..4]+@($before,(Path $line)))
    foreach($s in @($line)+$others+@($a,$b,$c)){if($s){$s.Delete()}}
  }
  [IO.File]::WriteAllText([IO.Path]::GetFullPath($OutputPath),"[`n$($rows -join ",`n")`n]`n")
}finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
