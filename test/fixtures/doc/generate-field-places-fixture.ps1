# Makes field-places.doc and field-chapters.doc with Word 16: tables of contents and indexes in cells, boxes, notes and
# headers, and page numbers with a chapter. The .json files hold the page of every paragraph. No Word setting is changed.
# usage: powershell -File generate-field-places-fixture.ps1 -Dir <folder>
param([string]$Dir = $PSScriptRoot)
$word = New-Object -ComObject Word.Application
$fields = 0
function Field($range, [string]$code) { $script:f = $d.Fields.Add($range, -1, $code, $false); [void]$f.Update() }
function EndOf([int]$i) { $r = $d.Paragraphs.Item($i).Range; $d.Range($r.End - 1, $r.End - 1) }
function Inside($range) { $r = $range.Duplicate; if ($r.Text -match "[`r`a]$") { [void]$r.MoveEnd(1, -1) }; $r }
function After($range) { $r = Inside $range; $r.Collapse(0); $r }
function Finish([string]$name) {
	$d.RemovePersonalInformation = $true; $d.EmbedTrueTypeFonts = $false
	$pages = foreach ($story in $d.StoryRanges) { for ($s = $story; $s; $s = $s.NextStoryRange) { if ($s.StoryType -le 2) { foreach ($p in $s.Paragraphs) { $r = $p.Range; $at = $r.Start; $r.Collapse(1); "[$($s.StoryType), $at, $($r.Information(1))]" } } } }
	[IO.File]::WriteAllText("$Dir\$name.json", "[$($pages -join ', ')]`n")
	$d.SaveAs2([ref]"$Dir\$name.doc", [ref]0); $d.Close([ref]0)
}
try {
	$word.DisplayAlerts = 0
	$d = $word.Documents.Add(); $d.SetCompatibilityMode(11); $d.Styles.Item(-1).Font.Name = 'Arial'; $d.Styles.Item(-1).Font.Kerning = 0
	$d.Content.Text = "Top`rIntro`rOne`rNotes here`rtable`rTwo`rMore`rLast"
	3, 6 | ForEach-Object { $d.Paragraphs.Item($_).Style = -2 }
	$d.Paragraphs.Item(6).PageBreakBefore = -1
	Field (EndOf 3) 'XE "apple"'; Field (EndOf 6) 'XE "apple"'; Field (EndOf 7) 'XE "berry:red" \b'
	$notes = foreach ($i in 4, 7) { $n = $d.Footnotes.Add((EndOf $i)); $n.Range.Text = "note $i"; $n }
	Field (After $notes[0].Range) 'XE "apple"'; Field (After $notes[1].Range) 'XE "note"'
	$e = $d.Endnotes.Add((EndOf 4)); $e.Range.Text = 'end note'; Field (After $e.Range) 'XE "apple" \i'
	$box = $d.Shapes.AddTextbox(1, 300, 50, 150, 150, (EndOf 4)); $box.TextFrame.TextRange.Text = 'Box'; $box.TextFrame.TextRange.Paragraphs.Item(1).Style = -2
	Field (After $box.TextFrame.TextRange) 'XE "boxed"'
	$last = $d.Endnotes.Add((EndOf 7)); $last.Range.Text = 'x'
	$other = $d.Shapes.AddTextbox(1, 300, 250, 150, 150, (EndOf 4)); $other.TextFrame.TextRange.Text = 'x'
	$third = $d.Shapes.AddTextbox(1, 300, 450, 150, 80, (EndOf 4)); $third.TextFrame.TextRange.Text = 'x'
	$t = $d.Tables.Add($d.Paragraphs.Item(5).Range, 1, 3)
	$head = $d.Sections.Item(1).Headers.Item(1).Range; $head.Text = 'head'
	Field (After $notes[0].Range) 'TOC \o "1-3"'
	Field (Inside $last.Range) 'INDEX'
	Field (Inside $other.TextFrame.TextRange) 'TOC \o "1-3"'
	Field (Inside $third.TextFrame.TextRange) 'INDEX'
	Field (After $head) 'TOC \o "1-3"'
	Field (Inside $t.Cell(1, 1).Range) 'TOC \o "1-3"'
	Field (Inside $t.Cell(1, 2).Range) 'INDEX \h "A"'
	Field (Inside $t.Cell(1, 3).Range) 'INDEX \c 2'
	Field (EndOf 1) 'INDEX'
	$d.Repaginate(); [void]$d.Fields.Update(); [void]$d.Fields.Update()
	Finish 'field-places'

	$d = $word.Documents.Add(); $d.SetCompatibilityMode(11); $d.Styles.Item(-1).Font.Name = 'Arial'; $d.Styles.Item(-1).Font.Kerning = 0
	$lines = 'pre', '#One', 'text', '##Sub', 'text', '#Two', 'text', 'text', '#Three', 'text', '##Sub two', 'last'
	$d.Content.Text = ($lines -replace '#', '') -join "`r"
	$list = $d.ListTemplates.Add($true)
	1, 2 | ForEach-Object { $level = $list.ListLevels.Item($_); $level.NumberFormat = ('Part %1.', '%1.%2')[$_ - 1]; $level.NumberStyle = 0; $level.TrailingCharacter = 0; $level.LinkedStyle = "Heading $_" }
	for ($i = 1; $i -le 12; $i++) { if ($lines[$i - 1] -match '^#') { $d.Paragraphs.Item($i).Style = - ($lines[$i - 1].LastIndexOf('#') + 2) } }
	3, 5, 8, 12 | ForEach-Object { $d.Paragraphs.Item($_).PageBreakBefore = -1 }
	3, 7, 10 | ForEach-Object { Field (EndOf $_) 'XE "k"' }
	$n = $d.Footnotes.Add((EndOf 7)); $n.Range.Text = 'note'; Field (After $n.Range) 'XE "k"'
	$d.Content.InsertAfter("`r`r`r")
	Field (EndOf 13) 'INDEX'; Field $d.Range($d.Content.End - 2, $d.Content.End - 2) 'TOC \o "1-2"'
	$pages = $d.Sections.Item(1).Footers.Item(1).PageNumbers; $pages.IncludeChapterNumber = $true; $pages.HeadingLevelForChapter = 0; $pages.ChapterPageSeparator = 4
	$d.Repaginate(); [void]$d.Fields.Update(); [void]$d.Fields.Update()
	Finish 'field-chapters'
} finally {
	while ($word.Documents.Count) { $word.Documents.Item(1).Close([ref]0) }
	$word.Quit([ref]0)
}
