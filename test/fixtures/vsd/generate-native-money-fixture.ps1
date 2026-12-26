# Amounts of money in the rows of one shape, made for this file. Runs in an own invisible Visio.
param([Parameter(Mandatory)][string]$Path)
$ErrorActionPreference='Stop'
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
try{
  $app.AlertResponse=7;$doc=$app.Documents.Add('')
  $doc.Title='Owned money fixture';$doc.Creator='Fixture Author';$doc.Company='Fixture Organization'
  $s=$doc.Pages.Item(1).DrawRectangle(1,1,3,2)
  $rows=[ordered]@{Euro='CY(12.5,"EUR")';Yen='CY(-3,"JPY")';Dinar='CY(1.23456,"KWD")';Bare='CY(-7,"XXX")';Late='CY(5,"RSD")';Old='CY(180143985094.8198,"ATS")';Sum='User.Euro*3+User.Bare';Share='User.Euro/CY(8,"EUR")';Bad='User.Euro+User.Yen'}
  foreach($name in $rows.Keys){[void]$s.AddNamedRow(242,$name,0)}
  foreach($name in $rows.Keys){$s.CellsU("User.$name").FormulaU=$rows[$name]}
  [void]$s.AddNamedRow(243,'Price',0);$s.CellsU('Prop.Price.Type').FormulaU='7';$s.CellsU('Prop.Price').FormulaU='CY(19.99,"GBP")'
  $doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($Path),0)
}finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
