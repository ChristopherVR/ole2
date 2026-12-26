# Exports the first 12 pages of each native-*.vsd here as SVG from an own invisible Visio, for outlines-from-svg.mjs.
# OutputFolder must be a full path of a folder that exists.
param([Parameter(Mandatory)][string]$OutputFolder)
$ErrorActionPreference='Stop'
$folder=(Resolve-Path $OutputFolder).Path
$app=New-Object -ComObject Visio.InvisibleApp
try{
  $app.AlertResponse=7
  foreach($file in Get-ChildItem $PSScriptRoot -Filter 'native-*.vsd'){
    $doc=$app.Documents.OpenEx($file.FullName,458)  # a copy, read only, without macros, windows and listing
    foreach($page in @($doc.Pages)|Select-Object -First 12){$page.Export((Join-Path $folder "$($file.BaseName)-$($page.ID).svg"))}
    $doc.Saved=$true;$doc.Close()
  }
}finally{$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
