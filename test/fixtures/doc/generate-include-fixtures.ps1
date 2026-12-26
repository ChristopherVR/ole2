# Makes include-source.doc, include-target.doc and include-result.doc with Word 16: a document with styles, lists, a table
# and a picture; one with INCLUDETEXT fields; and that one after Word has updated them. No Word setting is changed.
# usage: powershell -File generate-include-fixtures.ps1 -Dir <folder with objects-input-a.png>
param([string]$Dir = $PSScriptRoot)
$word = New-Object -ComObject Word.Application
function Start-Document($font, $size, $after) {
	$script:d = $word.Documents.Add(); $d.SetCompatibilityMode(11)
	$n = $d.Styles.Item(-1); $n.Font.Name = $font; $n.Font.Size = $size; $n.Font.Kerning = 0; $n.ParagraphFormat.SpaceAfter = $after; $n.ParagraphFormat.LineSpacingRule = 0
}
function Save-Document($name) { $d.RemovePersonalInformation = $true; $d.EmbedTrueTypeFonts = $false; $d.SaveAs2([ref]"$Dir\$name.doc", [ref]0) }
function EndOf([int]$i) { $r = $d.Paragraphs.Item($i).Range; $d.Range($r.End - 1, $r.End - 1) }
try {
	$word.DisplayAlerts = 0
	Start-Document 'Georgia' 11 6
	$d.Styles.Item(-1).ParagraphFormat.Alignment = 3
	$s = $d.Styles.Add('Mine', 1); $s.Font.Name = 'Verdana'; $s.Font.Color = 255; $s.ParagraphFormat.LeftIndent = 30
	$s = $d.Styles.Add('Both', 1); $s.Font.Name = 'Verdana'; $s.Font.Size = 9; $s.ParagraphFormat.SpaceBefore = 3; [void]$s.ParagraphFormat.TabStops.Add(200)
	$s = $d.Styles.Add('Kid', 1); $s.BaseStyle = 'Both'; $s.Font.Bold = 1
	$s = $d.Styles.Add('Letters', 2); $s.Font.Italic = 1; $s.Font.Name = 'Courier New'
	$s = $d.Styles.Add('Counted', 1)
	$d.Content.Text = "Head`rplain with bold here`rmine para`rboth para`rkid`rnum one`rnum two`rbullet`rtable`rpicture: `rcentred `rcounted`rlast"
	$r = $d.Paragraphs.Item(2).Range
	$d.Range($r.Start, $r.Start + 5).Style = 'Letters'; $d.Range($r.Start + 11, $r.Start + 15).Font.Bold = 1; $q = $d.Range($r.Start + 16, $r.Start + 20); $q.Font.Name = 'Tahoma'; $q.Font.Size = 15
	(1, 'Heading 1'), (3, 'Mine'), (4, 'Both'), (5, 'Kid'), (12, 'Counted') | ForEach-Object { $d.Paragraphs.Item([int]$_[0]).Style = [string]$_[1] }
	$list = $d.ListTemplates.Add($true); $l = $list.ListLevels.Item(1); $l.NumberFormat = '(%1)'; $l.NumberStyle = 0; $l.TextPosition = 40; $l.LinkedStyle = 'Counted'
	$list = $d.ListTemplates.Add($true); $l = $list.ListLevels.Item(1); $l.NumberFormat = '%1.'; $l.NumberStyle = 0; $l.TextPosition = 40
	$d.Range($d.Paragraphs.Item(6).Range.Start, $d.Paragraphs.Item(7).Range.End).ListFormat.ApplyListTemplate($list)
	$list = $d.ListTemplates.Add($true); $l = $list.ListLevels.Item(1); $l.NumberFormat = [string][char]0x2022; $l.NumberStyle = 23; $l.TextPosition = 25
	$d.Paragraphs.Item(8).Range.ListFormat.ApplyListTemplate($list); $d.Paragraphs.Item(8).SpaceAfter = 20
	$d.Paragraphs.Item(11).Alignment = 1; $d.Paragraphs.Item(13).Range.Font.Color = 16711680
	[void]$d.InlineShapes.AddPicture("$Dir\objects-input-a.png", $false, $true, (EndOf 10))
	[void]$d.Fields.Add((EndOf 11), -1, '= 2+3', $false)
	$x = $d.Content.Duplicate; [void]$x.Find.Execute('with bold'); [void]$d.Bookmarks.Add('span', $d.Range($x.Start, $d.Paragraphs.Item(4).Range.Start + 4))
	[void]$d.Bookmarks.Add('lines', $d.Range($d.Paragraphs.Item(3).Range.Start, $d.Paragraphs.Item(4).Range.End))
	$t = $d.Tables.Add($d.Paragraphs.Item(9).Range, 2, 2); $t.Borders.Enable = 1
	(1, 1), (1, 2), (2, 1), (2, 2) | ForEach-Object { $t.Cell($_[0], $_[1]).Range.Text = "c$($_[0])$($_[1])" }
	$t.Cell(1, 2).Range.Style = 'Mine'; $t.Cell(2, 1).Shading.BackgroundPatternColor = 65535; [void]$d.Bookmarks.Add('grid', $t.Range)
	Save-Document 'include-source'; $d.Close([ref]0)

	Start-Document 'Arial' 10 0
	$s = $d.Styles.Add('Both', 1); $s.Font.Name = 'Times New Roman'; $s.Font.Size = 14; $s.Font.Bold = 1; $s.Font.Italic = 1
	$d.Content.Text = "first`r`rA  B`rC  D`rtable`rlast"
	$d.Paragraphs.Item(4).Range.Font.Bold = 1; $d.Paragraphs.Item(4).Range.Font.Name = 'Tahoma'
	$t = $d.Tables.Add($d.Paragraphs.Item(5).Range, 1, 2); $t.Cell(1, 1).Range.Text = 'x '
	$path = "$Dir\include-source.doc".Replace('\', '\\'); $fields = @()
	$r = $t.Cell(1, 1).Range; $places = $d.Range($r.End - 1, $r.End - 1), $d.Range($d.Paragraphs.Item(4).Range.Start + 2, $d.Paragraphs.Item(4).Range.Start + 2), $d.Range($d.Paragraphs.Item(3).Range.Start + 2, $d.Paragraphs.Item(3).Range.Start + 2), (EndOf 2)
	$codes = 'grid', 'span \* CHARFORMAT', 'lines', ''
	0..3 | ForEach-Object { $f = $d.Fields.Add($places[$_], -1, 'QUOTE x', $false); $f.Code.Text = " INCLUDETEXT `"include-source.doc`" $($codes[$_])"; $f.Result.Text = 'old' }
	Save-Document 'include-target'
	foreach ($f in $d.Fields) { $f.Code.Text = $f.Code.Text.Replace('include-source.doc', $path) }
	foreach ($i in $d.Fields.Count..1) { [void]$d.Fields.Item($i).Update() }
	foreach ($f in $d.Fields) { if ($f.Code.Text -match 'INCLUDETEXT') { $f.Code.Text = $f.Code.Text.Replace($path, 'include-source.doc') } }
	Save-Document 'include-result'; $d.Close([ref]0)
} finally {
	while ($word.Documents.Count) { $word.Documents.Item(1).Close([ref]0) }
	$word.Quit([ref]0)
}
