# Draws shapes and connectors for each case of a list on an own page, in an own invisible Visio, saves the drawing, and
# then edits a shape. Each case of -ListPath (JSON) has `c`, cells of the page and their formulas; `s`, rectangles as
# [x, y, width, height]; `o`, the shapes that connectors avoid; `l`, connectors as [begin, end], where an end is the
# index of a shape, a place [x, y] or a point of a shape {"at":[shape, share of the width, share of the height]}; `t`, the
# cell ObjType of the connectors once they are drawn; and `op`, ["move", shape, x, y], ["size", shape, width, height], ["del", shape]
# or ["obj", shape, value of the cell ObjType]. The paths of the connectors before and after go to -OutPath, with an
# "a" before the end of a line jump; -SavePath keeps the drawing before the edits.
param([Parameter(Mandatory)][string]$ListPath,[Parameter(Mandatory)][string]$OutPath,[Parameter(Mandatory)][string]$SavePath)
$ErrorActionPreference='Stop'
$inv=[Globalization.CultureInfo]::InvariantCulture
function Join-End($c,$end,$to,$shapes){
  if($to -is [array]){$c.CellsU("${end}X").ResultIU=[double]$to[0];$c.CellsU("${end}Y").ResultIU=[double]$to[1]}
  elseif($to.at){$s=$shapes[$to.at[0]];$r=$s.AddRow(7,-2,153);$s.CellsSRC(7,$r,0).FormulaU='Width*'+([double]$to.at[1]).ToString($inv);$s.CellsSRC(7,$r,1).FormulaU='Height*'+([double]$to.at[2]).ToString($inv);$c.CellsU("${end}X").GlueTo($s.CellsSRC(7,$r,0))}
  else{$c.CellsU("${end}X").GlueTo($shapes[$to].CellsU('PinX'))}
}
function Read-Path($c){
  $dx=$c.CellsU('PinX').ResultIU-$c.CellsU('LocPinX').ResultIU;$dy=$c.CellsU('PinY').ResultIU-$c.CellsU('LocPinY').ResultIU
  @(for($r=1;$r -lt $c.RowCount(10);$r++){
    $x,$y=($c.CellsSRC(10,$r,0).ResultIU+$dx),($c.CellsSRC(10,$r,1).ResultIU+$dy)
    "$(if($c.RowType(10,$r) -eq 140){'a'})$([Math]::Round($x,5).ToString($inv)),$([Math]::Round($y,5).ToString($inv))"
  }) -join ' '
}
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
try{
  $app.AlertResponse=7;$app.EventsEnabled=$false;$doc=$app.Documents.Add('');$cases=@()
  foreach($case in (Get-Content -Raw $ListPath|ConvertFrom-Json)){
    $page=if($cases.Count){$doc.Pages.Add()}else{$doc.Pages.Item(1)}
    foreach($name in 'PageWidth','PageHeight'){$page.PageSheet.CellsU($name).FormulaU='20 in'}
    foreach($cell in $case.c.PSObject.Properties){$page.PageSheet.CellsU($cell.Name).FormulaU=$cell.Value}
    $shapes=@($case.s|ForEach-Object{$x,$y,$w,$h=[double[]]$_;$page.DrawRectangle($x-$w/2,$y-$h/2,$x+$w/2,$y+$h/2)})
    foreach($i in $case.o){$shapes[$i].CellsU('ObjType').FormulaU='1'}
    if(-not $cases.Count){$first=$page.Drop($app.ConnectorToolDataObject,1,1);$first.Delete()}
    $lines=@($case.l|ForEach-Object{$c=$page.Drop($app.ConnectorToolDataObject,1,1);Join-End $c 'Begin' $_[0] $shapes;Join-End $c 'End' $_[1] $shapes;$c})
    if($null -ne $case.t){foreach($c in $lines){$c.CellsU('ObjType').FormulaU="$($case.t)"}}
    $cases+=@{op=$case.op;shapes=$shapes;lines=$lines;before=@($lines|ForEach-Object{Read-Path $_})}
  }
  $doc.Title='Owned route fixture';$doc.Creator='Fixture Author';$doc.Company='Fixture Organization'
  $doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($SavePath),0)
  $rows=foreach($case in $cases){
    $shape=$case.shapes[$case.op[1]]
    switch($case.op[0]){
      'move'{$shape.SetCenter([double]$case.op[2],[double]$case.op[3])}
      'obj'{$shape.CellsU('ObjType').FormulaU="$($case.op[2])"}
      'size'{$shape.CellsU('Width').ResultIU=[double]$case.op[2];$shape.CellsU('Height').ResultIU=[double]$case.op[3]}
      'del'{$shape.Delete()}
    }
    "`t"+(@($case.before,@($case.lines|ForEach-Object{Read-Path $_}))|ConvertTo-Json -Compress -Depth 5)
  }
  [IO.File]::WriteAllText([IO.Path]::GetFullPath($OutPath),"[`n"+($rows -join ",`n")+"`n]`n")
}finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
