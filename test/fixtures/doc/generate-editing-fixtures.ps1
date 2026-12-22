# Makes structure-replies.doc, table-style.doc, autotext.dot, shapes-group.doc and shapes-linked.doc with an installed Word.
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

	# Shapes can only be grouped and linked this way in the old layout.
	$d = $word.Documents.Add()
	$d.SetCompatibilityMode(11)
	$d.Content.Text = "First paragraph`rSecond"
	$s = $d.Shapes
	$a = $s.AddShape(1, 50, 100, 80, 40); $a.Name = 'R1'; $a.Fill.ForeColor.RGB = 255
	$b = $s.AddTextbox(1, 150, 120, 100, 50); $b.Name = 'T1'; $b.TextFrame.TextRange.Text = 'Box text'
	$c = $s.AddShape(9, 60, 200, 40, 40); $c.Name = 'O1'
	$g = $s.Range(@('R1', 'T1')).Group(); $g.Name = 'G1'
	$h = $s.Range(@('G1', 'O1')).Group(); $h.Name = 'G2'
	$e = $s.AddShape(1, 300, 300, 30, 30); $e.Name = 'R2'
	Save-Document $d 'shapes-group.doc' 0

	$d = $word.Documents.Add()
	$d.SetCompatibilityMode(11)
	$d.Content.Text = "First paragraph`rSecond"
	$x = @(1..3 | ForEach-Object { $q = $d.Shapes.AddTextbox(1, 50, 100 * $_, 100, 40); $q.Name = "B$_"; $q })
	$x[0].TextFrame.Next = $x[1].TextFrame
	$x[1].TextFrame.Next = $x[2].TextFrame
	$x[0].TextFrame.TextRange.Text = (1..12 | ForEach-Object { "line $_" }) -join "`r"
	$z = $d.Shapes.AddTextbox(1, 300, 100, 100, 40); $z.TextFrame.TextRange.Text = 'Other'
	Save-Document $d 'shapes-linked.doc' 0
} finally {
	$word.Quit($false)
}
