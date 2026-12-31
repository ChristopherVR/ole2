# Calculates the formulas of picture-results.json, all of them FORMAT with a picture, in an own invisible Visio and
# writes the texts. Dates and money follow the settings of the computer; the file in this folder was made with English
# (United States), short dates as yyyy-MM-dd and the dollar.
param([Parameter(Mandatory)][string]$InputPath,[Parameter(Mandatory)][string]$OutputPath)
$ErrorActionPreference='Stop'
$formulas=Get-Content -Raw $InputPath|ConvertFrom-Json|ForEach-Object{$_[0]}
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
try{
  $app.AlertResponse=7;$doc=$app.Documents.Add('');$shape=$doc.Pages.Item(1).DrawRectangle(1,1,3,2)
  [void]$shape.AddNamedRow(242,'T',0);$cell=$shape.CellsU('User.T')
  $rows=foreach($formula in $formulas){$cell.FormulaU=$formula;ConvertTo-Json -Compress -EscapeHandling Default @($formula,$cell.ResultStr(''))}
  [IO.File]::WriteAllText([IO.Path]::GetFullPath($OutputPath),"[`n$($rows -join ",`n")`n]`n")
}finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
