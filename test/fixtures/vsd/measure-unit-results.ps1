# Calculates the formulas of unit-results.json in an own invisible Visio and writes the results: text, value in
# Visio's internal units, unit and error. The texts of dates and money follow the settings of the computer; the file
# in this folder was made with English (United States), short dates as yyyy-MM-dd and the dollar.
param([Parameter(Mandatory)][string]$InputPath,[Parameter(Mandatory)][string]$OutputPath)
$ErrorActionPreference='Stop'
$formulas=Get-Content -Raw $InputPath|ConvertFrom-Json|ForEach-Object{$_[0]}
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
try{
  $app.AlertResponse=7;$doc=$app.Documents.Add('');$cell=$null;$count=0
  $rows=foreach($formula in $formulas){
    if($count++%200 -eq 0){$shape=$doc.Pages.Item(1).DrawRectangle(1,1,3,2);[void]$shape.AddNamedRow(242,'T',0);$cell=$shape.CellsU('User.T')}
    $cell.FormulaForceU=$formula;$value=[double]::Parse($cell.ResultIU.ToString('G15',[cultureinfo]::InvariantCulture),[cultureinfo]::InvariantCulture)
    $unit=$cell.Units;if($cell.Error){$value=0;$unit=32}  # a cell with an error keeps its last value
    ConvertTo-Json -Compress -EscapeHandling Default @($formula,$cell.ResultStr(''),$value,$unit,$cell.Error)
  }
  [IO.File]::WriteAllText([IO.Path]::GetFullPath($OutputPath),"[`n$($rows -join ",`n")`n]`n")
}finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
