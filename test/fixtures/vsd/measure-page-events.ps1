# Repeats the pages of page-events.json in an own invisible Visio and writes the connectors after each event. Each case
# is [cells of the page, shapes, events, states]: shapes as x, y, width, height and 1 for those that connectors avoid;
# a state lists the connectors that the event changed as index:path, or all of them after `= ` when one is gone. A
# corner with ~ ends a jump, and @ gives the code for leading the connector anew where the case has such codes.
param([Parameter(Mandatory)][string]$InputPath,[Parameter(Mandatory)][string]$OutputPath)
$ErrorActionPreference='Stop'
$inv=[cultureinfo]::InvariantCulture
if(Get-Process VISIO -ErrorAction SilentlyContinue){throw 'Close Visio first.'}
$cases=Get-Content -Raw $InputPath|ConvertFrom-Json -AsHashtable
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
function Same($a,$b){[Math]::Abs($a-$b) -lt 1e-5}
function Path($c,$codes){
  $count=$c.RowCount(10)
  $p=@(for($i=1;$i -lt $count;$i++){$x=0.0;$y=0.0;$c.XYToPage($c.CellsSRC(10,$i,0).ResultIU,$c.CellsSRC(10,$i,1).ResultIU,[ref]$x,[ref]$y);$jump=($i -gt 1) -and ($c.RowType(10,$i) -ne 139);,@($x,$y,$jump)})
  $kept=for($i=0;$i -lt $p.Count;$i++){
    if($i -and $i -lt $p.Count-1 -and -not $p[$i][2] -and -not $p[$i+1][2] -and (((Same $p[$i-1][0] $p[$i][0]) -and (Same $p[$i][0] $p[$i+1][0])) -or ((Same $p[$i-1][1] $p[$i][1]) -and (Same $p[$i][1] $p[$i+1][1])))){continue}
    "$([Math]::Round($p[$i][0],5).ToString($inv)),$([Math]::Round($p[$i][1],5).ToString($inv))$(if($p[$i][2]){'~'})"
  }
  ($kept -join ' ')+$(if($codes){"@$([int]$c.CellsU('ConFixedCode').ResultIU)"})
}
try{
  $app.AlertResponse=7;$app.EventsEnabled=$false;$doc=$app.Documents.Add('')
  # The first connector of a session is not routed.
  $page=$doc.Pages.Item(1);$a=$page.DrawRectangle(1,1,2,2);$b=$page.DrawRectangle(4,1,5,2);$a.AutoConnect($b,0,$app.ConnectorToolDataObject)
  $rows=foreach($case in $cases){
    $page=$doc.Pages.Add();foreach($name in 'PageWidth','PageHeight'){$page.PageSheet.CellsU($name).FormulaU='20 in'}
    foreach($name in $case[0].Keys){$page.PageSheet.CellsU($name).FormulaU=[string]$case[0][$name]}
    $shapes=@(foreach($v in $case[1]){$s=$page.DrawRectangle($v[0]-$v[2]/2,$v[1]-$v[3]/2,$v[0]+$v[2]/2,$v[1]+$v[3]/2);if($v.Count -gt 4){$s.CellsU('ObjType').FormulaU='1'};$s})
    $lines=[Collections.Generic.List[object]]::new();$old=@()
    $codes=[string]$case[3] -match '@'
    $states=foreach($e in $case[2]){
      switch($e[0]){
        'join'{$shapes[$e[1]].AutoConnect($shapes[$e[2]],0,$app.ConnectorToolDataObject);$lines.Add($page.Shapes.Item($page.Shapes.Count))}
        'move'{$shapes[$e[1]].SetCenter([double]$e[2],[double]$e[3])}
        'size'{$shapes[$e[1]].CellsU('Width').FormulaU="$($e[2].ToString($inv)) in";$shapes[$e[1]].CellsU('Height').FormulaU="$($e[3].ToString($inv)) in"}
        'code'{$lines[$e[1]].CellsU('ConFixedCode').FormulaU=[string]$e[2]}
        'del'{$lines[$e[1]].Delete();$lines.RemoveAt($e[1])}
        'front'{$lines[$e[1]].BringToFront()}
        'back'{$lines[$e[1]].SendToBack()}
      }
      $now=@(foreach($line in $lines){Path $line $codes})
      if($now.Count -lt $old.Count){"= $($now -join '|')"}else{@(for($i=0;$i -lt $now.Count;$i++){if($i -ge $old.Count -or $now[$i] -ne $old[$i]){"${i}:$($now[$i])"}}) -join '|'}
      $old=$now
    }
    ConvertTo-Json -Compress -Depth 5 -EscapeHandling Default @($case[0],$case[1],$case[2],@($states))
    $page.Delete(0)
  }
  [IO.File]::WriteAllText([IO.Path]::GetFullPath($OutputPath),"[`n`t$($rows -join ",`n`t")`n]`n")
}finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
