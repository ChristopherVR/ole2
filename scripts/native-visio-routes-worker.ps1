# Draws dynamic connectors in an own invisible Visio and writes the paths that Visio chose.
# Each line of -ListPath is `style;shapes;options`. Shapes are `kind,x,y,width,height,angle` (r rectangle,
# e ellipse, d diamond, t triangle, l L-shape, a rectangle with a round end, b the same with a part of an ellipse, u U-shape, s star, g group, p rectangle
# with a connection point on each side, q one more in the centre, c only that) separated by spaces, and `+` behind any kind
# adds the four points of p;
# the connector joins the first two, others are obstacles. Options are `Name=formula` cells of the page,
# separated by spaces, and `move=x,y`: the second shape is drawn there first and moved afterwards.
# An option `line=a,b` draws another connector between shapes a and b before the first one.
# With -SavePath every case keeps its page, and the drawing is saved in the format of Visio 2003-2010.
# Output lines are `case<TAB>path` with corners `x,y` in page coordinates, lines of other connectors after `|`.
param([Parameter(Mandatory)][string]$ListPath,[Parameter(Mandatory)][string]$OutPath,[Parameter(Mandatory)][string]$ProofPath,[string]$SavePath)
$ErrorActionPreference='Stop'
Add-Type -TypeDefinition @'
using System;using System.Runtime.InteropServices;
public static class RouteWindow { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hwnd,out uint pid); }
'@
$inv=[Globalization.CultureInfo]::InvariantCulture
function Num([string]$t){[double]::Parse($t,$inv)}
function Text([double]$v){[Math]::Round($v,5).ToString('0.#####',$inv)}
function Add-Poly($page,$k,$x,$y,$w,$h,$pts){
  $a=[double[]]::new($pts.Count*2);for($i=0;$i -lt $pts.Count;$i++){$a[2*$i]=$x+($pts[$i][0]-0.5)*$w;$a[2*$i+1]=$y+($pts[$i][1]-0.5)*$h}
  return $page.DrawPolyline($a,8)
}
# A rectangle whose right side is an arc.
function Add-Round($page,$l,$b,$w,$h,[int]$tag,$cells){
  $s=$page.DrawRectangle($l,$b,$l+$w,$b+$h);while($s.RowCount(10) -gt 3){[void]$s.DeleteRow(10,3)}
  $s.CellsSRC(10,2,0).FormulaU='Width*0.75'
  $n=$s.AddRow(10,-2,$tag);for($i=0;$i -lt $cells.Count;$i++){$s.CellsSRC(10,$n,$i).FormulaU=$cells[$i]}
  foreach($at in @('Width*0','Height*1'),@('Width*0','Height*0')){$n=$s.AddRow(10,-2,139);$s.CellsSRC(10,$n,0).FormulaU=$at[0];$s.CellsSRC(10,$n,1).FormulaU=$at[1]}
  return $s
}
function Add-Points($s,$pts){
  [void]$s.AddSection(7);foreach($q in $pts){$n=$s.AddRow(7,-2,153);$s.CellsSRC(7,$n,0).FormulaU="Width*$($q[0].ToString($inv))";$s.CellsSRC(7,$n,1).FormulaU="Height*$($q[1].ToString($inv))"}
}
function Add-Target($page,[string]$spec){
  $p=$spec.Split(',');$k=$p[0].Substring(0,1);$x=Num $p[1];$y=Num $p[2];$w=Num $p[3];$h=Num $p[4];$l=$x-$w/2;$b=$y-$h/2
  switch -CaseSensitive ($k){
    'r'{$s=$page.DrawRectangle($l,$b,$l+$w,$b+$h)}
    'e'{$s=$page.DrawOval($l,$b,$l+$w,$b+$h)}
    'd'{$s=Add-Poly $page $k $x $y $w $h @(@(0,0.5),@(0.5,1),@(1,0.5),@(0.5,0),@(0,0.5))}
    't'{$s=Add-Poly $page $k $x $y $w $h @(@(0,0),@(0.5,1),@(1,0),@(0,0))}
    'l'{$s=Add-Poly $page $k $x $y $w $h @(@(0,0),@(0,1),@(0.4,1),@(0.4,0.4),@(1,0.4),@(1,0),@(0,0))}
    'a'{$s=Add-Round $page $l $b $w $h 140 @('Width*0.75','Height*1','Width*-0.25')}
    'b'{$s=Add-Round $page $l $b $w $h 144 @('Width*0.75','Height*1','Width*1','Height*0.5','0 deg','Width/Height*0.5')}
    'u'{$s=Add-Poly $page $k $x $y $w $h @(@(0,0),@(0,1),@(0.3,1),@(0.3,0.4),@(0.7,0.4),@(0.7,1),@(1,1),@(1,0),@(0,0))}
    's'{$s=Add-Poly $page $k $x $y $w $h @(@(0,0.5),@(0.35,0.65),@(0.5,1),@(0.65,0.65),@(1,0.5),@(0.65,0.35),@(0.5,0),@(0.35,0.35),@(0,0.5))}
    'p'{$s=$page.DrawRectangle($l,$b,$l+$w,$b+$h);Add-Points $s @(@(0.5,0),@(1,0.5),@(0.5,1),@(0,0.5))}
    'q'{$s=$page.DrawRectangle($l,$b,$l+$w,$b+$h);Add-Points $s @(@(0.5,0),@(1,0.5),@(0.5,1),@(0,0.5),@(0.5,0.5))}
    'c'{$s=$page.DrawRectangle($l,$b,$l+$w,$b+$h);Add-Points $s @(,@(0.5,0.5))}
    'g'{$i=$page.DrawRectangle($l,$b,$l+$w,$b+$h);$j=$page.DrawOval($l+$w/4,$b+$h/4,$l+$w/2,$b+$h/2);$q=$page.CreateSelection(0,0,$null);$q.Select($i,2);$q.Select($j,2);$s=$q.Group()}
  }
  if($p[0].Length -gt 1){Add-Points $s @(@(0.5,0),@(1,0.5),@(0.5,1),@(0,0.5))}
  if($p.Count -gt 5){$s.CellsU('Angle').FormulaU="$($p[5]) deg"}
  return $s
}
function Add-Line($page,$from,$to){
  $c=$page.Drop($app.ConnectorToolDataObject,1,1)
  $c.CellsU('BeginX').GlueTo($from.CellsU('PinX'));$c.CellsU('EndX').GlueTo($to.CellsU('PinX'));return $c
}
function Read-Path($c){
  $dx=$c.CellsU('PinX').ResultIU-$c.CellsU('LocPinX').ResultIU;$dy=$c.CellsU('PinY').ResultIU-$c.CellsU('LocPinY').ResultIU
  $n=$c.RowCount(10);$o=for($r=1;$r -lt $n;$r++){"$(Text ($c.CellsSRC(10,$r,0).ResultIU+$dx)),$(Text ($c.CellsSRC(10,$r,1).ResultIU+$dy))"+$(if($c.RowType(10,$r) -gt 139){'~'})}
  return $o -join ' '
}
$app=$null;$doc=$null;$w=[IO.StreamWriter]::new($OutPath);$w.AutoFlush=$true
try{
  $app=New-Object -ComObject Visio.InvisibleApp;$app.Visible=$false;$app.EventsEnabled=$false;$app.AlertResponse=7
  [uint32]$id=0;[void][RouteWindow]::GetWindowThreadProcessId([IntPtr]$app.WindowHandle32,[ref]$id)
  $o=Get-Process -Id $id;@{processId=$o.Id;startTicks=$o.StartTime.ToUniversalTime().Ticks;executable=$o.Path}|ConvertTo-Json|Set-Content $ProofPath
  $app.UndoEnabled=$false;$app.ShowChanges=$false;$app.DeferRecalc=0
  $doc=$app.Documents.Add('')
  # The first connector of a session is not routed.
  $first=$true
  foreach($line in @('0;r,3,3,1,1 r,6,6,1,1')+[IO.File]::ReadAllLines($ListPath)){
    if(-not $line.Trim()){continue}
    $page=$doc.Pages.Add()
    try{
      $f=$line.Split(';');$sheet=$page.PageSheet
      $sheet.CellsU('RouteStyle').FormulaU=$f[0]
      $move=$null;$lines=@()
      foreach($opt in ($f.Count -gt 2 ? $f[2].Split(' ',[StringSplitOptions]::RemoveEmptyEntries) : @())){
        $name,$value=$opt.Split('=',2)
        if($name -eq 'move'){$move=$value.Split(',')}elseif($name -eq 'line'){$lines+=,$value.Split(',')}
        else{$sheet.CellsU($name).FormulaU=$value.Replace('_',' ')}
      }
      $shapes=@();$specs=$f[1].Split(' ');$n=0
      foreach($spec in $specs){
        if($n -eq 1 -and $move){$p=$spec.Split(',');$p[1]=$move[0];$p[2]=$move[1];$spec=$p -join ','}
        $s=Add-Target $page $spec;if($n -gt 1){$s.CellsU('ObjType').FormulaU='1'};$shapes+=$s;$n++
      }
      $others=@(foreach($pair in $lines){Add-Line $page $shapes[[int]$pair[0]] $shapes[[int]$pair[1]]})
      $c=Add-Line $page $shapes[0] $shapes[1]
      if($move){$p=$specs[1].Split(',');$shapes[1].SetCenter((Num $p[1]),(Num $p[2]))}
      $all=@(Read-Path $c)+@($others|ForEach-Object{Read-Path $_})
      if(-not $first){$w.WriteLine("$line`t"+($all -join '|'))}
    }catch{$w.WriteLine("$line`t!"+$_.Exception.Message.Replace("`n",' '))}
    if($first -or -not $SavePath){$page.Delete(0)};$first=$false
  }
  if($SavePath){
    $doc.Title='Owned route fixture';$doc.Creator='Fixture Author';$doc.Company='Fixture Organization'
    $doc.Pages.Item(1).Delete(0);$doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($SavePath),0)
  }
}finally{$w.Close();if($doc){$doc.Saved=$true;$doc.Close()};if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}}
