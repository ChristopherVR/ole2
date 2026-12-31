# Repeats line-jump-edits.json in an own invisible Visio. It holds cases that were drawn and changed in one session
# (`drawn`), and cases of which the drawing was saved and opened in between (`opened`). Each case is [page cells, places of
# squares, pairs that connectors join, changes, results]. Changes are ["move", square, x, y], ["del", square],
# ["delline", connector], ["line", square, square] for a new connector, and ["front", connector] or ["back", connector].
# There is a result for the start and one for each change, with the rows of every connector, empty for one that is
# gone: a point, "a" for an arc with its bow, "m" for a gap, and "p" for a polyline with its formula.
param([Parameter(Mandatory)][string]$InputPath,[Parameter(Mandatory)][string]$OutputPath)
$ErrorActionPreference='Stop'
$inv=[cultureinfo]::InvariantCulture
$cases=Get-Content -Raw $InputPath|ConvertFrom-Json
$names='LineJumpCode','LineJumpStyle','LineJumpFactorX','LineJumpFactorY','PageLineJumpDirX','PageLineJumpDirY'
function N($v){[Math]::Round($v,6).ToString($inv)}
function Rows($c){
  $dx=$c.CellsU('PinX').ResultIU-$c.CellsU('LocPinX').ResultIU;$dy=$c.CellsU('PinY').ResultIU-$c.CellsU('LocPinY').ResultIU
  $rows=for($i=1;$i -lt $c.RowCount(10);$i++){
    $type=$c.RowType(10,$i);$at="$(N ($c.CellsSRC(10,$i,0).ResultIU+$dx)),$(N ($c.CellsSRC(10,$i,1).ResultIU+$dy))"
    switch($type){140{"a$at,$(N $c.CellsSRC(10,$i,2).ResultIU)"} 139{$at} 138{if($i -eq 1){$at}else{"m$at"}} 193{"p$at,$($c.CellsSRC(10,$i,2).FormulaU -replace ' ')"} default{"t$type"}}
  }
  $rows -join ' '
}
function Join-Shapes($a,$b){$c=$page.Drop($app.ConnectorToolDataObject,1,1);$c.CellsU('BeginX').GlueTo($a.CellsU('PinX'));$c.CellsU('EndX').GlueTo($b.CellsU('PinX'));$c}
function Square($x,$y){$page.DrawRectangle($x-0.5,$y-0.5,$x+0.5,$y+0.5)}
function Results{$lines|ForEach-Object{if($_){Rows $_}else{''}}}
function Change($op){
  switch($op[0]){
    'move'{$squares[$op[1]].SetCenter([double]$op[2],[double]$op[3])}
    'del'{$squares[$op[1]].Delete()}
    'delline'{$lines[$op[1]].Delete();$lines[$op[1]]=$null}
    'line'{[void]$lines.Add((Join-Shapes $squares[$op[1]] $squares[$op[2]]))}
    'front'{$lines[$op[1]].BringToFront()}
    'back'{$lines[$op[1]].SendToBack()}
  }
}
function Write-Case($case,$results){ConvertTo-Json -Compress -Depth 6 @($case[0],$case[1],$case[2],$case[3],$results)}
function Start-Visio{
  $script:app=New-Object -ComObject Visio.InvisibleApp;$app.AlertResponse=7;$app.EventsEnabled=$false;$app.UndoEnabled=$false;$app.ShowChanges=$false
  $script:doc=$app.Documents.Add('')
  # The first connector of a session is not routed.
  $script:page=$doc.Pages.Add();[void](Join-Shapes (Square 3 3) (Square 6 6));$page.Delete(0)
}
function Stop-Visio{if($app){foreach($d in @($app.Documents)){$d.Saved=$true};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app);$script:app=$null}}
$app=$null;$parts=@{}
try{
  foreach($kind in 'drawn','opened'){
    $list=$cases.$kind;$kept=[Collections.Generic.List[object]]::new()
    # Visio stops drawing the jumps of LineJumpCode 4 and 5 after some time, so it starts again before that.
    $parts[$kind]=for($n=0;$n -lt $list.Count;$n++){
      if($n%20 -eq 0){Stop-Visio;Start-Visio}
      $case=$list[$n];$page=$doc.Pages.Add();$page.Name="Case $n"
      foreach($name in 'PageWidth','PageHeight'){$page.PageSheet.CellsU($name).FormulaU='20 in'}
      for($i=0;$i -lt 6;$i++){$page.PageSheet.CellsU($names[$i]).FormulaU=([double]$case[0][$i]).ToString($inv)}
      $squares=@($case[1]|ForEach-Object{Square ([double]$_[0]) ([double]$_[1])})
      $lines=[Collections.ArrayList]::new();foreach($pair in $case[2]){[void]$lines.Add((Join-Shapes $squares[$pair[0]] $squares[$pair[1]]))}
      $results=@(,@(Results))
      if($kind -eq 'drawn'){foreach($op in $case[3]){Change $op;$results+=,@(Results)};$page.Delete(0);Write-Case $case $results;continue}
      $kept.Add(@{Case=$case;Page=$page.Name;Results=$results;Squares=@($squares|ForEach-Object{$_.ID});Lines=@($lines|ForEach-Object{$_.ID})})
      if($n%20 -ne 19 -and $n -ne $list.Count-1){continue}
      $path=[IO.Path]::GetFullPath("$OutputPath.vsd");if(Test-Path $path){Remove-Item $path}
      $doc.Version=0xB0000;[void]$doc.SaveAsEx($path,0);$doc.Saved=$true;$doc.Close();$doc=$app.Documents.OpenEx($path,458)
      foreach($item in $kept){
        $page=$doc.Pages.ItemU($item.Page);$squares=@($item.Squares|ForEach-Object{$page.Shapes.ItemFromID($_)})
        $lines=[Collections.ArrayList]::new();foreach($id in $item.Lines){[void]$lines.Add($page.Shapes.ItemFromID($id))}
        $results=$item.Results;foreach($op in $item.Case[3]){Change $op;$results+=,@(Results)}
        Write-Case $item.Case $results
      }
      $kept.Clear()
    }
  }
}finally{Stop-Visio}
$text=foreach($kind in 'drawn','opened'){"`"$kind`": [`n$($parts[$kind] -join ",`n")`n]"}
[IO.File]::WriteAllText([IO.Path]::GetFullPath($OutputPath),"{`n$($text -join ",`n")`n}`n")
