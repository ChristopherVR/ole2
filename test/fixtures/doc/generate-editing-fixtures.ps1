# Makes structure-replies.doc, table-style.doc and autotext.dot with an installed Word.
param([Parameter(Mandatory)][string]$OutDir)
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$word.AutomationSecurity = 3
function Save-Document($doc, $name, $format) {
	$doc.SaveAs([ref]"$OutDir\$name", [ref]$format)
	$doc.Close($false)
}
try {
	$d = $word.Documents.Add()
	$d.Content.Text = 'Alpha beta gamma delta'
	$c = $d.Comments.Add($d.Range(0, 5), 'Parent')
	[void]$c.Replies.Add($c.Range, 'Reply one')
	[void]$c.Replies.Add($c.Range, 'Reply two')
	[void]$d.Comments.Add($d.Range(8, 12), 'Other')
	Save-Document $d 'structure-replies.doc' 0

	$d = $word.Documents.Add()
	$s = $d.Styles.Add('My Table', 3)
	$s.Table.Borders.Enable = 1
	$s.Font.Bold = 1
	$s.ParagraphFormat.Alignment = 1
	$s.Table.Condition(0).Shading.BackgroundPatternColor = 255
	$s.Table.Condition(0).Font.Italic = 1
	$t = $d.Tables.Add($d.Range(0, 0), 2, 2)
	$t.Style = 'My Table'
	$t.Cell(1, 1).Range.Text = 'A'
	$t.Cell(2, 2).Range.Text = 'B'
	Save-Document $d 'table-style.doc' 0

	$d = $word.Documents.Add([Type]::Missing, $true)
	$d.Content.Text = 'Template body'
	Save-Document $d 'autotext.dot' 1
	$d = $word.Documents.Open("$OutDir\autotext.dot", $false, $false, $false)
	$template = $word.Templates | Where-Object { $_.FullName -like '*autotext.dot' }
	[void]$template.AutoTextEntries.Add('entryone', $d.Range(0, 8))
	[void]$template.AutoTextEntries.Add('entrytwo', $d.Range(9, 13))
	$d.Save()
	$d.Close($false)
} finally {
	$word.Quit($false)
}
