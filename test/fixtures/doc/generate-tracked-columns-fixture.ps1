# Makes tracked-columns.doc and tracked-columns-result.doc with Word 16: tables whose columns come, go and change their
# width, a shape and a comment that go, all while the document tracks changes. No Word setting is changed: TrackRevisions
# belongs to the document.
# usage: powershell -File generate-tracked-columns-fixture.ps1 -Dir <folder>
param([string]$Dir = $PSScriptRoot)
$word = New-Object -ComObject Word.Application
try {
	$word.DisplayAlerts = 0
	$d = $word.Documents.Add(); $d.SetCompatibilityMode(11); $d.RemovePersonalInformation = $true
	$n = $d.Styles.Item(-1); $n.Font.Name = 'Arial'; $n.Font.Size = 10; $n.Font.Kerning = 0; $n.ParagraphFormat.SpaceAfter = 0; $n.ParagraphFormat.LineSpacingRule = 0
	$widths = (3, 400), (2, 80), (1, 0), (3, 300), (2, 50), (1, 0)
	$d.Content.Text = "shape here`rnoted text`r" + (($widths | ForEach-Object { "table`r" }) -join '')
	foreach ($i in 8..3) {
		$r = $d.Paragraphs.Item($i).Range; $t = $d.Tables.Add($d.Range($r.End - 1, $r.End - 1), 2, 3); $t.Rows.LeftIndent = 0
		$w = $widths[$i - 3]; $t.PreferredWidthType = $w[0]; if ($w[1]) { $t.PreferredWidth = $w[1] }
		1..2 | ForEach-Object { $row = $_; 1..3 | ForEach-Object { $t.Cell($row, $_).Range.Text = "$row$_" } }
	}
	[void]$d.Shapes.AddShape(1, 300, 20, 60, 40, $d.Range(3, 3)); [void]$d.Comments.Add($d.Range(12, 16), 'note')
	$d.SaveAs2([ref]"$Dir\tracked-columns.doc", [ref]0)
	$d.TrackRevisions = $true
	$t = @($d.Tables | ForEach-Object { $_ })
	[void]$t[0].Columns.Add(); [void]$t[1].Columns.Add($t[1].Columns.Item(2)); [void]$t[2].Columns.Add()
	$t[3].Columns.Item(2).Delete(); $t[4].Columns.Item(2).Width = 60; $t[5].Columns.Item(2).Delete()
	$d.Shapes.Item(1).Select(); [void]$word.Selection.Delete()
	$d.Comments.Item(1).Delete()
	$d.SaveAs2([ref]"$Dir\tracked-columns-result.doc", [ref]0)
} finally {
	while ($word.Documents.Count) { $word.Documents.Item(1).Close([ref]0) }
	$word.Quit([ref]0)
}
