<#
Writes a DOC in which Word uses each of its built-in table and list styles, the
source of src/doc-table-style-data.ts:

  pwsh -STA -File scripts/generate-doc-table-styles.ps1 -Output <styles.doc>
  bun scripts/generate-doc-table-styles.ts <styles.doc>
#>
param([Parameter(Mandatory)][string]$Output)
$ErrorActionPreference = 'Stop'
$accents = 1..6 | ForEach-Object { "Accent $_" }
$names = @()
foreach ($group in @(@('Simple', 3), @('Classic', 4), @('Colorful', 3), @('Columns', 5), @('Grid', 8), @('List', 8), @('3D effects', 3), @('Subtle', 2), @('Web', 3))) {
	1..$group[1] | ForEach-Object { $names += "Table $($group[0]) $_" }
}
$names += 'Table Contemporary', 'Table Elegant', 'Table Professional', 'Table Theme', 'Table Grid', 'Table Grid Light'
1..5 | ForEach-Object { $names += "Plain Table $_" }
foreach ($base in 'Light Shading', 'Light List', 'Light Grid', 'Medium Shading 1', 'Medium Shading 2', 'Medium List 1', 'Medium List 2', 'Medium Grid 1', 'Medium Grid 2', 'Medium Grid 3', 'Dark List', 'Colorful Shading', 'Colorful List', 'Colorful Grid') {
	$names += $base
	$accents | ForEach-Object { $names += "$base - $_" }
}
foreach ($number in '1 Light', '2', '3', '4', '5 Dark', '6 Colorful', '7 Colorful') {
	foreach ($kind in 'Grid', 'List') {
		$names += "$kind Table $number"
		$accents | ForEach-Object { $names += "$kind Table $number - $_" }
	}
}
$word = New-Object -ComObject Word.Application
try {
	$word.Visible = $false
	$word.DisplayAlerts = 0
	$word.AutomationSecurity = 3
	$document = $word.Documents.Add()
	foreach ($name in $names) {
		$end = $document.Range($document.Content.End - 1, $document.Content.End - 1)
		$end.InsertParagraphAfter()
		$end = $document.Range($document.Content.End - 1, $document.Content.End - 1)
		$document.Tables.Add($end, 1, 1).Style = $name
	}
	foreach ($name in '1 / 1.1 / 1.1.1', '1 / a / i', 'Article / Section') {
		$document.Content.InsertAfter("`rlist")
		$document.Paragraphs.Last.Range.Style = $name
	}
	$document.SaveAs2([IO.Path]::GetFullPath($Output), 0)
	$document.Close($false)
	"$($names.Count) table styles written"
} finally {
	$word.Quit($false)
}
