# Draws rectangles and dynamic connectors in an own hidden Visio, saves the drawing in the format of
# Visio 2003-2010, moves one shape of every page and saves it again.
# Lines of -ListPath: `x,y,width,height ...;from,to ...;shape,x,y`, with the shapes counted from 0.
param([string]$ListPath="$PSScriptRoot\..\test\fixtures\vsd\native-crossings.txt",
  [string]$BeforePath="$PSScriptRoot\..\test\fixtures\vsd\native-crossings.vsd",
  [string]$AfterPath="$PSScriptRoot\..\test\fixtures\vsd\native-crossings-moved.vsd")
$ErrorActionPreference='Stop'
$inv=[Globalization.CultureInfo]::InvariantCulture
function Num([string]$t){[double]::Parse($t,$inv)}
$app=$null;$doc=$null
try{
  $app=New-Object -ComObject Visio.InvisibleApp;$app.Visible=$false;$app.EventsEnabled=$false;$app.AlertResponse=7
  $app.UndoEnabled=$false;$app.ShowChanges=$false;$app.DeferRecalc=0
  $doc=$app.Documents.Add('');$doc.Title='Owned crossing fixture';$doc.Creator='Fixture Author';$doc.Company='Fixture Organization'
  function Add-Line($page,$from,$to){
    $c=$page.Drop($app.ConnectorToolDataObject,1,1)
    $c.CellsU('BeginX').GlueTo($from.CellsU('PinX'));$c.CellsU('EndX').GlueTo($to.CellsU('PinX'))
  }
  # The first connector of a session is not routed.
  $page=$doc.Pages.Add();Add-Line $page $page.DrawRectangle(1,1,2,2) $page.DrawRectangle(4,4,5,5);$page.Delete(0)
  $moves=@()
  foreach($line in [IO.File]::ReadAllLines($ListPath)){
    if(-not $line.Trim()){continue}
    $f=$line.Split(';');$page=$doc.Pages.Add();$page.PageSheet.CellsU('RouteStyle').FormulaU='0'
    $shapes=@(foreach($spec in $f[0].Split(' ')){
      $x,$y,$w,$h=$spec.Split(',')|ForEach-Object{Num $_};$page.DrawRectangle($x-$w/2,$y-$h/2,$x+$w/2,$y+$h/2)
    })
    foreach($pair in $f[1].Split(' ')){$a,$b=$pair.Split(',');Add-Line $page $shapes[[int]$a] $shapes[[int]$b]}
    $moves+=,@($page,$f[2])
  }
  $doc.Pages.Item(1).Delete(0);$doc.Version=0xB0000
  [void]$doc.SaveAsEx([IO.Path]::GetFullPath($BeforePath),0)
  foreach($item in $moves){
    $n,$x,$y=$item[1].Split(',');$item[0].Shapes.Item([int]$n+1).SetCenter((Num $x),(Num $y))
  }
  [void]$doc.SaveAsEx([IO.Path]::GetFullPath($AfterPath),0)
}finally{
  if($doc){$doc.Saved=$true;$doc.Close()}
  if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
}
