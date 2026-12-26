# Three masters (a shape, a group and a line) with instances on a page each, before and after Visio deletes the outer
# shape of every master. Runs in an own invisible Visio.
param([Parameter(Mandatory)][string]$BeforePath,[Parameter(Mandatory)][string]$AfterPath)
$ErrorActionPreference='Stop'
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
try{
  $app.AlertResponse=7;$doc=$app.Documents.Add('')
  $doc.Title='Owned emptied master fixture';$doc.Creator='Fixture Author';$doc.Company='Fixture Organization'
  $masters=@()
  foreach($kind in 'Single','Group','Line'){
    $page=if($masters.Count){$doc.Pages.Add()}else{$doc.Pages.Item(1)};$page.Name=$kind
    $m=$doc.Masters.Add();$m.Name=$kind;$masters+=$m
    if($kind -eq 'Group'){[void]$m.DrawRectangle(0,0,2,1);[void]$m.DrawOval(0.5,0.25,1.5,0.75);$g=$m.CreateSelection(1).Group();$g.Text='Inside'}
    elseif($kind -eq 'Line'){[void]$m.DrawLine(0,0,2,1)}
    else{$g=$m.DrawRectangle(0,0,2,1);$g.Text='Inside';[void]$g.AddSection(7);[void]$g.AddRow(7,-2,153)}
    $first=$page.Drop($m,2,2);$second=$page.Drop($m,6,3);$second.CellsU('Width').FormulaU='3 in';$second.Text='Own'
    if($kind -ne 'Line'){$second.CellsU('Angle').FormulaU='30 deg'}
    $third=$page.Drop($m,4,7);$third.CellsU('FillForegnd').FormulaU='2';$other=$page.DrawRectangle(6,6,7,7)
    if($kind -eq 'Line'){continue}
    $k=$page.Drop($app.ConnectorToolDataObject,1,1);$k.CellsU('BeginX').GlueTo($first.CellsU('PinX'));$k.CellsU('EndX').GlueTo($third.CellsU('PinX'))
    $member=$page.Drop($m,8,8);$both=$page.CreateSelection(0);$both.Select($other,2);$both.Select($member,2);[void]$both.Group()
  }
  $doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($BeforePath),0)
  foreach($m in $masters){$open=$m.Open();$open.Shapes.Item(1).Delete();$open.Close()}
  $doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($AfterPath),0)
}finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
