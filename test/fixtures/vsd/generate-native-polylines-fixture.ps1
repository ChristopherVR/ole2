# Shapes whose outlines have polyline rows, filled and not, and user cells that ask for lengths, places, angles and
# parts along them. Made for this file with an own invisible Visio.
param([Parameter(Mandatory)][string]$Path)
$ErrorActionPreference='Stop'
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
$outlines=@(
  @('Corner',$true,'193|2|1|POLYLINE(1,1,2,0.2)'),
  @('Corner open',$false,'193|1.6|0.5|POLYLINE(1,1,0.3,0.6)'),
  @('Relative',$true,'193|2|1|POLYLINE(0,0,0.5,0.8,0.7,0.1)'),
  @('Between lines',$true,'139|1|0.2','193|2|1|POLYLINE(1,1,2,0.2)','139|0|1'),
  @('Closed',$true,'193|1.4|0.8|POLYLINE(1,1,1.3,0.1)','139|0.1|0.2'),
  @('No corner',$false,'193|1.1|0.3|POLYLINE(0,1)'),
  @('No corner first',$true,'193|1.1|0.3|POLYLINE(0,1)','139|0.4|0.9'),
  @('After arc',$false,'140|0.5|0.9|0.05','193|1.3|0.3|POLYLINE(1,1,0.7,0.1)','140|1.7|0.9|-0.1'),
  @('Two parts',$true,'139|0.9|0.7','138|1.5|0.6','193|1.3|0.3|POLYLINE(0,0,0.3,0.2)'),
  @('Many corners',$false,'193|0.5|0.1|POLYLINE(1,1,0.4,0.8,0.9,0.3,1.2,0.9,1.8,0.4)'),
  @('Short start',$true,'193|1.65|0.2|POLYLINE(1,1,0.15,0.2,1.15,0.2)'))
$G='Geometry1.Path';$ask=@("SEGMENTCOUNT($G)","PATHLENGTH($G)","PATHLENGTH($G,1)","PATHLENGTH($G,2)")
foreach($t in '-0.2','0','0.12','0.3','0.55','0.8','0.97','0.995','1','1.3'){$ask+="POINTALONGPATH($G,$t)","ANGLEALONGPATH($G,$t)","PATHSEGMENT($G,$t)","POINTALONGPATH($G,$t,0.05,1)"}
foreach($at in '0,0','1,1','0.7,0.1','1.9,0.9','0.3,0.9','-1,0.3'){$ask+="NEARESTPOINTONPATH($G,$at)"}
try{
  $app.AlertResponse=7;$doc=$app.Documents.Add('')
  $doc.Title='Owned polyline fixture';$doc.Creator='Fixture Author';$doc.Company='Fixture Organization'
  $page=$doc.Pages.Item(1);$place=0
  foreach($outline in $outlines){
    $s=$page.DrawRectangle(1,1+$place,3,2+$place);$place++;$s.NameU=$outline[0]
    while($s.RowCount(10) -gt 2){[void]$s.DeleteRow(10,2)}
    $s.CellsU('Geometry1.X1').FormulaU='0.1';$s.CellsU('Geometry1.Y1').FormulaU='0.2';if(-not $outline[1]){$s.CellsU('Geometry1.NoFill').FormulaU='TRUE'}
    foreach($row in $outline[2..99]){$cells=$row.Split('|');$r=$s.AddRow(10,-2,[int]$cells[0]);for($i=1;$i -lt $cells.Count;$i++){$s.CellsSRC(10,$r,$i-1).FormulaU=$cells[$i]}}
    $n=0;foreach($formula in $ask){$n++;[void]$s.AddNamedRow(242,"P$n",0);$s.CellsU("User.P$n").FormulaU=$formula}
  }
  $doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($Path),0)
}finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
