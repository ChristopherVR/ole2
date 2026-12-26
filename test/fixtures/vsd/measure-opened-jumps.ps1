# Repeats opened-line-jumps.json in an own invisible Visio. Each case is [page cells, places of squares, pairs that
# connectors join, change]: the drawing is saved and opened again before the change, which is ["move", square, x, y],
# ["square", square] or ["line", connector] for a deletion, or ["join", square, square] for a new connector. The two
# results give the rows of every connector, empty for one that is gone: a point, "a" for an arc with its bow, "m" for a gap.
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
$folder=[IO.Path]::GetFullPath("$OutputPath.drawings");[void](New-Item -ItemType Directory -Force $folder)
$script:app=$null
function Start-Visio{$script:app=New-Object -ComObject Visio.InvisibleApp;$script:id=$app.ProcessID;$app.AlertResponse=7;$app.EventsEnabled=$false}
function Stop-Visio{if($app){try{foreach($d in @($app.Documents)){$d.Saved=$true};$app.Quit()}catch{Stop-Process -Id $id -Force};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app);$script:app=$null}}
$names='LineJumpCode','LineJumpStyle','LineJumpFactorX','LineJumpFactorY','PageLineJumpDirX','PageLineJumpDirY'
$out=[object[]]::new($cases.Count)
try{
  Start-Visio
  # The first connector of a session is not routed.
  $doc=$app.Documents.Add('');$page=$doc.Pages.Item(1);[void](Join-Shapes (Square 3 3) (Square 6 6));$doc.Saved=$true;$doc.Close()
  $drawn=for($n=0;$n -lt $cases.Count;$n++){
    $case=$cases[$n];$doc=$app.Documents.Add('');$page=$doc.Pages.Item(1)
    foreach($name in 'PageWidth','PageHeight'){$page.PageSheet.CellsU($name).FormulaU='20 in'}
    for($i=0;$i -lt 6;$i++){$page.PageSheet.CellsU($names[$i]).FormulaU=([double]$case[0][$i]).ToString($inv)}
    $squares=@($case[1]|ForEach-Object{Square ([double]$_[0]) ([double]$_[1])})
    $lines=@($case[2]|ForEach-Object{Join-Shapes $squares[$_[0]] $squares[$_[1]]})
    [pscustomobject]@{Squares=@($squares|ForEach-Object{$_.ID});Lines=@($lines|ForEach-Object{$_.ID});Before=@($lines|ForEach-Object{Rows $_})}
    $path="$folder/$n.vsd";if(Test-Path $path){Remove-Item $path};$doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($path),0);$doc.Saved=$true;$doc.Close()
  }
  # Visio can fail to delete a shape after it led connectors, so deletions come first, and a failed one again in a new Visio.
  Stop-Visio;Start-Visio
  foreach($n in 0..($cases.Count-1)|Sort-Object{$cases[$_][3][0] -in 'move','join'},{$_}){
    $case=$cases[$n];$change=$case[3];$ids=$drawn[$n];$after=$null
    foreach($try in 1,2){
      try{
        $doc=$app.Documents.OpenEx([IO.Path]::GetFullPath("$folder/$n.vsd"),458);$page=$doc.Pages.Item(1);$gone=0;$lineIds=$ids.Lines
        if($change[0] -eq 'move'){$page.Shapes.ItemFromID($ids.Squares[$change[1]]).SetCenter([double]$change[2],[double]$change[3])}
        elseif($change[0] -eq 'join'){$lineIds+=(Join-Shapes $page.Shapes.ItemFromID($ids.Squares[$change[1]]) $page.Shapes.ItemFromID($ids.Squares[$change[2]])).ID}
        else{$gone=if($change[0] -eq 'line'){$lineIds[$change[1]]}else{$ids.Squares[$change[1]]};$page.Shapes.ItemFromID($gone).Delete()}
        $after=@($lineIds|ForEach-Object{if($_ -eq $gone){''}else{Rows $page.Shapes.ItemFromID($_)}})
        $doc.Saved=$true;$doc.Close();break
      }catch{if($try -eq 2){throw};Write-Output "case $n again: $_";Stop-Visio;Start-Visio}
    }
    $out[$n]=ConvertTo-Json -Compress -Depth 5 @($case[0],$case[1],$case[2],$change,$ids.Before,$after)
  }
}finally{Stop-Visio}
[IO.File]::WriteAllText([IO.Path]::GetFullPath($OutputPath),"[`n$($out -join ",`n")`n]`n")
