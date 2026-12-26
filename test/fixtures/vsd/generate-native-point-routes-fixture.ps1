# Draws a connector between points on the sides of two rectangles, for each case of a list, in an own invisible Visio.
# Each line of -ListPath is `x,y,width,height;x,y,width,height;i,k;x,y`: both rectangles, the number of the point on
# each (0 bottom, 1 right, 2 top, 3 left), and the place to which the second one is moved. The paths before and after go
# to -OutPath; -SavePath keeps the drawing before the moves.
param([Parameter(Mandatory)][string]$ListPath,[Parameter(Mandatory)][string]$OutPath,[Parameter(Mandatory)][string]$SavePath)
$ErrorActionPreference='Stop'
$inv=[Globalization.CultureInfo]::InvariantCulture
function Nums([string]$t){,@($t.Split(',')|ForEach-Object{[double]::Parse($_,$inv)})}
function Add-Rectangle($page,$r){
  $s=$page.DrawRectangle($r[0]-$r[2]/2,$r[1]-$r[3]/2,$r[0]+$r[2]/2,$r[1]+$r[3]/2);[void]$s.AddSection(7)
  foreach($at in @(0.5,0),@(1,0.5),@(0.5,1),@(0,0.5)){$n=$s.AddRow(7,-2,153);$s.CellsSRC(7,$n,0).FormulaU="Width*$($at[0].ToString($inv))";$s.CellsSRC(7,$n,1).FormulaU="Height*$($at[1].ToString($inv))"}
  $s
}
function Read-Path($c){
  $dx=$c.CellsU('PinX').ResultIU-$c.CellsU('LocPinX').ResultIU;$dy=$c.CellsU('PinY').ResultIU-$c.CellsU('LocPinY').ResultIU
  ,@(for($r=1;$r -lt $c.RowCount(10);$r++){,@([Math]::Round($c.CellsSRC(10,$r,0).ResultIU+$dx,5),[Math]::Round($c.CellsSRC(10,$r,1).ResultIU+$dy,5))})
}
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
try{
  $app.AlertResponse=7;$doc=$app.Documents.Add('');$cases=@()
  foreach($line in [IO.File]::ReadAllLines($ListPath)){
    if(-not $line.Trim()){continue}
    $p=$line.Split(';');$page=if($cases.Count){$doc.Pages.Add()}else{$doc.Pages.Item(1)}
    $a=Add-Rectangle $page (Nums $p[0]);$b=Add-Rectangle $page (Nums $p[1]);$k=Nums $p[2]
    $c=$page.Drop($app.ConnectorToolDataObject,1,1)
    $c.CellsU('BeginX').GlueTo($a.CellsSRC(7,[int]$k[0],0));$c.CellsU('EndX').GlueTo($b.CellsSRC(7,[int]$k[1],0))
    $cases+=@{shape=$b;line=$c;to=(Nums $p[3]);before=(Read-Path $c)}
  }
  $doc.Title='Owned route fixture';$doc.Creator='Fixture Author';$doc.Company='Fixture Organization'
  $doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($SavePath),0)
  $rows=foreach($case in $cases){$case.shape.SetCenter($case.to[0],$case.to[1]);"`t"+(@($case.to,$case.before,(Read-Path $case.line))|ConvertTo-Json -Compress -Depth 5)}
  [IO.File]::WriteAllText([IO.Path]::GetFullPath($OutPath),"[`n"+($rows -join ",`n")+"`n]`n")
}finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
