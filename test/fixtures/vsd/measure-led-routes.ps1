# Draws the connectors of a list of routes in an own invisible Visio and writes the paths that it chose. Each case is
# [cells, shapes, path]: cells of the page in inches (or numbers of a style), and boxes as x, y, width and height. A
# connector joins the first two boxes; it avoids the others. A box can name one connection point after that, as shares
# of its size, to which the connector is then glued. Of the first two, one with only x and y is an end that is not
# glued. What comes after the path is kept as it is. A box after `~` keeps `ObjType` 0, so only some connectors avoid it.
param([Parameter(Mandatory)][string]$InputPath,[Parameter(Mandatory)][string]$OutputPath)
$ErrorActionPreference='Stop'
$inv=[cultureinfo]::InvariantCulture
if(Get-Process VISIO -ErrorAction SilentlyContinue){throw 'Close Visio first.'}
$cases=Get-Content -Raw $InputPath|ConvertFrom-Json
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
function Same($a,$b){[Math]::Abs($a-$b) -lt 1e-5}
function Path($c){
  $p=@(for($i=1;$i -lt $c.RowCount(10);$i++){$x=0.0;$y=0.0;$c.XYToPage($c.CellsSRC(10,$i,0).ResultIU,$c.CellsSRC(10,$i,1).ResultIU,[ref]$x,[ref]$y);,@($x,$y)})
  $kept=for($i=0;$i -lt $p.Count;$i++){
    if($i -and $i -lt $p.Count-1 -and (((Same $p[$i-1][0] $p[$i][0]) -and (Same $p[$i][0] $p[$i+1][0])) -or ((Same $p[$i-1][1] $p[$i][1]) -and (Same $p[$i][1] $p[$i+1][1])))){continue}
    "$([Math]::Round($p[$i][0],5).ToString($inv)),$([Math]::Round($p[$i][1],5).ToString($inv))"
  }
  $kept -join ' '
}
try{
  $app.AlertResponse=7;$app.EventsEnabled=$false;$doc=$app.Documents.Add('');$page=$doc.Pages.Item(1)
  foreach($name in 'PageWidth','PageHeight'){$page.PageSheet.CellsU($name).FormulaU='20 in'}
  $usual=@{RouteStyle='0'}
  foreach($axis in 'X','Y'){$usual["AvenueSize$axis"]='0.375 in';$usual["BlockSize$axis"]='0.25 in';$usual["LineToNode$axis"]='0.125 in'}
  # The first connector of a session is not routed.
  $first=$true
  $rows=foreach($case in (,$cases[0])+$cases){
    $cells=@{};foreach($item in $case[0].Split(' ',[StringSplitOptions]::RemoveEmptyEntries)){$name,$value=$item.Split('=');$cells[$name]=if($name -eq 'RouteStyle'){$value}else{"$value in"}}
    foreach($name in $usual.Keys){$page.PageSheet.CellsU($name).FormulaU=if($cells[$name]){$cells[$name]}else{$usual[$name]}}
    $points=@{};$n=0
    $shapes=@(foreach($text in $case[1].Split(' ')){
      $v=[double[]]$text.TrimStart('~').Split(',');if($v.Count -eq 2){$n++;,$v;continue}
      $s=$page.DrawRectangle($v[0]-$v[2]/2,$v[1]-$v[3]/2,$v[0]+$v[2]/2,$v[1]+$v[3]/2)
      if($n -gt 1 -and $text[0] -ne '~'){$s.CellsU('ObjType').FormulaU='1'}
      if($v.Count -gt 4){[void]$s.AddRow(7,-2,0);$points[$n]=$true;foreach($cell in 0,1){$s.CellsSRC(7,0,$cell).FormulaU="$(('Width','Height')[$cell])*$($v[4+$cell].ToString($inv))"}}
      $n++;$s})
    $line=$page.Drop($app.ConnectorToolDataObject,1,1)
    foreach($end in 0,1){if($shapes[$end] -is [array]){foreach($i in 0,1){$line.CellsU(('Begin','End')[$end]+('X','Y')[$i]).FormulaU="$($shapes[$end][$i].ToString($inv)) in"};continue}
      $to=if($points[$end]){$shapes[$end].CellsSRC(7,0,0)}else{$shapes[$end].CellsU('PinX')};$line.CellsU(('BeginX','EndX')[$end]).GlueTo($to)}
    if(-not $first){ConvertTo-Json -Compress -EscapeHandling Default (@($case[0],$case[1],(Path $line))+@($case|Select-Object -Skip 3))}
    $first=$false
    foreach($s in @($line)+@($shapes|Where-Object {$_ -isnot [array]})){$s.Delete()}
  }
  [IO.File]::WriteAllText([IO.Path]::GetFullPath($OutputPath),"[`n`t$($rows -join ",`n`t")`n]`n")
}finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
