# Makes include-<kind>-source.doc, -target.doc and -result.doc with Word 16 for what an INCLUDETEXT brings along besides
# text: notes, comments, drawings, objects and sections. Each target has a field and something of the kind of its own;
# the result is the same document after Word has updated the field. No Word setting is changed.
# usage: powershell -File generate-include-parts-fixtures.ps1 -Dir <folder with objects-input-a.png> [-Kinds notes,comments]
param([string]$Dir = $PSScriptRoot, [string[]]$Kinds = @('notes', 'comments', 'drawings', 'objects', 'sections'))
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$none = [Type]::Missing
function Start-Document($text) {
	$script:d = $word.Documents.Add(); $d.SetCompatibilityMode(11)
	$n = $d.Styles.Item(-1); $n.Font.Name = 'Arial'; $n.Font.Size = 10; $n.Font.Kerning = 0; $n.ParagraphFormat.SpaceAfter = 0; $n.ParagraphFormat.LineSpacingRule = 0
	$d.Content.Text = $text
}
function Save-Document($name) { $d.EmbedTrueTypeFonts = $false; $d.SaveAs2([ref]"$Dir\$name.doc", [ref]0) }
function Close-Document { $d.Close([ref]0) }
function Find-Text($text) { $r = $d.Content.Duplicate; [void]$r.Find.Execute($text); $r }
function After($text) { $r = Find-Text $text; $d.Range($r.End, $r.End) }
function Break-Before($text) { $r = Find-Text $text; $d.Range($r.Start, $r.Start).InsertBreak(2) }
function Add-Comment($range, $text, $author, $initials) { $c = $d.Comments.Add($range, $text); $c.Author = $author; $c.Initial = $initials; $c }
function Add-Box($text, $left, $anchor, $shapes = $d.Shapes) { $b = $shapes.AddTextbox(1, $left, 20, 80, 40, $anchor); $b.TextFrame.TextRange.Text = $text; $b }
$source = @{
	notes = {
		[void]$d.Footnotes.Add((After 'alpha'), $none, 'foot one'); $n = $d.Footnotes.Add((After 'beta'), '*', 'foot star'); $n.Range.Words.Item(1).Font.Bold = 1
		$n = $d.Footnotes.Add((After 'second'), $none, "foot two`rmore"); $n.Range.Paragraphs.Item(2).Alignment = 1; [void]$d.Fields.Add($d.Footnotes.Item(3).Range.Characters.Last, -1, '= 4+4', $false)
		$n = $d.Endnotes.Add((After 'gamma'), $none, 'end one'); $n.Range.Font.Italic = 1
	}
	comments = {
		[void](Add-Comment (Find-Text 'alpha') 'about alpha' 'Ann Bee' 'AB')
		$c = Add-Comment ($d.Range((Find-Text 'beta').Start, (Find-Text 'second').End)) "about more`rtwo lines" 'Cy Dee' 'CD'; $c.Range.Paragraphs.Item(2).Range.Font.Bold = 1
		$a = $c.Replies.Add($c.Range, 'an answer'); $a.Author = 'Ann Bee'; $a.Initial = 'AB'
		[void]$d.Bookmarks.Add('part', $d.Range((Find-Text 'lpha').Start, (After 'gamma').Start)); [void]$d.Bookmarks.Add('tail', $d.Range((Find-Text 'gamma').Start, (After 'para').Start))
	}
	drawings = {
		$b = Add-Box "box text`rline" 100 (After 'one'); $b.TextFrame.TextRange.Paragraphs.Item(2).Range.Font.Bold = 1
		$q = $d.Shapes.AddShape(5, 200, 60, 50, 40, (After 'two')); $q.Fill.ForeColor.RGB = 255
		[void]$d.Shapes.AddPicture("$Dir\objects-input-a.png", $false, $true, 250, 80, 60, 40, (After 'second'))
		$x = Add-Box 'flows on into the next' 10 (After 'last'); $y = $d.Shapes.AddTextbox(1, 110, 120, 60, 60, (After 'last')); $x.TextFrame.Next = $y.TextFrame
		$g = Add-Box 'grouped' 20 (After 'last'); $g.Name = 'A'; $h = $d.Shapes.AddShape(9, 120, 20, 30, 30, (After 'last')); $h.Name = 'B'; [void]$d.Shapes.Range(@('A', 'B')).Group()
	}
	objects = {
		[void]$d.InlineShapes.AddOLEControl('Forms.CheckBox.1', (After 'second '))
		$o = $d.InlineShapes.AddOLEObject('Word.Document.8', $none, $false, $false, $none, $none, $none, (After 'alpha '))
	}
	sections = {
		Break-Before 'last'; Break-Before 'second'
		$s = $d.Sections.Item(1); $s.PageSetup.LeftMargin = 50; $s.Headers.Item(1).Range.Text = 'page '; [void]$d.Fields.Add($s.Headers.Item(1).Range.Characters.Last, 33); [void](Add-Box 'in head' 10 $none $s.Headers.Item(1).Shapes)
		$s = $d.Sections.Item(2); $s.PageSetup.TextColumns.SetCount(2); $s.Footers.Item(1).LinkToPrevious = $false; $s.Footers.Item(1).Range.Text = 'foot two'
		$d.Sections.Item(3).PageSetup.Orientation = 1
	}
}
$own = @{
	notes = { [void]$d.Footnotes.Add((After 'aa'), $none, 'own a'); [void]$d.Footnotes.Add((After 'ee'), $none, 'own e'); [void]$d.Endnotes.Add((After 'last'), $none, 'own end') }
	comments = { [void](Add-Comment (Find-Text 'aa') 'own a' 'Cy Dee' 'CD'); [void](Add-Comment (Find-Text 'ee') 'own e' 'Zed' 'Z') }
	drawings = { [void](Add-Box 'mine' 300 (After 'aa')); [void](Add-Box 'mine too' 300 (After 'last')) }
	objects = { }
	sections = { Break-Before 'last'; $d.Sections.Item(1).Headers.Item(1).Range.Text = 'own head'; $h = $d.Sections.Item(2).Headers.Item(1); $h.LinkToPrevious = $false; $h.Range.Text = 'own head two' }
}
try {
	$word.DisplayAlerts = 0; $word.AutomationSecurity = 3
	foreach ($kind in $Kinds) {
		$name = "include-$kind"
		Start-Document "one alpha two beta three gamma four`rsecond para here`rlast words"
		. $source[$kind]; Save-Document "$name-source"; Close-Document
		Start-Document "aa bb  cc dd`rlast ee"
		. $own[$kind]
		$codes = @(''); if ($kind -eq 'comments') { $codes = '', 'part', 'tail' }
		$fields = @(foreach ($code in $codes) { $f = $d.Fields.Add((After 'bb '), -1, 'QUOTE x', $false); $f.Code.Text = " INCLUDETEXT `"$name-source.doc`" $code"; $f.Result.Text = 'old'; $f })
		Save-Document "$name-target"
		foreach ($f in $fields) { $text = $f.Code.Text; $f.Code.Text = $text.Replace("$name-source.doc", "$Dir\$name-source.doc".Replace('\', '\\')); [void]$f.Update(); $f.Code.Text = $text }
		Save-Document "$name-result"; Close-Document; "made $name"
	}
} finally {
	while ($word.Documents.Count) { $word.Documents.Item(1).Close([ref]0) }
	$word.Quit([ref]0)
}
