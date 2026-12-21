param([string]$OutputDirectory = $PSScriptRoot)
# Repository-owned synthetic content only; requires desktop PowerPoint and STA:
# pwsh -STA -NoProfile -File test/fixtures/ppt/generate-editing-fixture.ps1
# Exercises outline placeholders, run and paragraph formatting, groups, rotated
# and flipped shapes, a connector, a hyperlink, a picture and several slides.
# Office SaveAs embeds timestamps/version details; pin each generated revision by hash.
$ErrorActionPreference = 'Stop'
$out = [IO.Path]::GetFullPath($OutputDirectory)
[void][IO.Directory]::CreateDirectory($out)
if (@(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count) { throw 'PowerPoint already running' }
$app = $null
$deck = $null
try {
    $app = New-Object -ComObject PowerPoint.Application
    $app.AutomationSecurity = 3
    $app.DisplayAlerts = 1
    $deck = $app.Presentations.Add(0)
    $deck.PageSetup.SlideWidth = 720
    $deck.PageSetup.SlideHeight = 540

    # Slide 1: title and body placeholders, whose text lives in the outline.
    $s1 = $deck.Slides.Add(1, 2) # ppLayoutText
    $s1.Shapes(1).TextFrame.TextRange.Text = 'Outline title'
    $body = $s1.Shapes(2).TextFrame.TextRange
    $body.Text = "First level`rSecond level`rCentered line"
    $body.Paragraphs(2).IndentLevel = 2
    $body.Paragraphs(3).ParagraphFormat.Alignment = 2
    $body.Paragraphs(3).ParagraphFormat.Bullet.Visible = 0
    $body.Paragraphs(1).Characters(1, 5).Font.Bold = -1
    $s1.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = 'Notes for slide one.'

    # Slide 2: formatted text boxes.
    $s2 = $deck.Slides.Add(2, 12) # ppLayoutBlank
    $rich = $s2.Shapes.AddTextbox(1, 40, 30, 600, 120)
    $rich.Name = 'RichText'
    $r = $rich.TextFrame.TextRange
    $r.Text = "Plain bold italic underlined`rRed Arial large`rNumbered item`rBulleted item"
    $r.Font.Name = 'Calibri'
    $r.Font.Size = 18
    $r.Characters(7, 4).Font.Bold = -1
    $r.Characters(12, 6).Font.Italic = -1
    $r.Characters(19, 10).Font.Underline = -1
    $r.Paragraphs(2).Font.Color.RGB = 255
    $r.Paragraphs(2).Font.Name = 'Arial'
    $r.Paragraphs(2).Font.Size = 28
    $r.Paragraphs(2).ParagraphFormat.Alignment = 3
    $r.Paragraphs(2).ParagraphFormat.SpaceWithin = 1.5
    $r.Paragraphs(2).ParagraphFormat.SpaceBefore = 0.5
    $r.Paragraphs(3).ParagraphFormat.Bullet.Visible = -1
    $r.Paragraphs(3).ParagraphFormat.Bullet.Type = 2
    $r.Paragraphs(4).ParagraphFormat.Bullet.Visible = -1
    $r.Paragraphs(4).ParagraphFormat.Bullet.Type = 1
    $r.Paragraphs(4).ParagraphFormat.Bullet.Character = 8226
    $link = $s2.Shapes.AddTextbox(1, 40, 260, 600, 40)
    $link.Name = 'LinkText'
    $link.TextFrame.TextRange.Text = 'Visit the example site today'
    $link.TextFrame.TextRange.Characters(11, 12).ActionSettings(1).Hyperlink.Address = 'https://example.com/'
    $empty = $s2.Shapes.AddShape(1, 40, 340, 120, 60)
    $empty.Name = 'EmptyBox'
    $empty.Fill.ForeColor.RGB = 65280
    $empty.Line.ForeColor.RGB = 255
    $empty.Line.Weight = 3

    # Slide 3: geometry.
    $s3 = $deck.Slides.Add(3, 12)
    $a = $s3.Shapes.AddShape(1, 60, 60, 100, 60); $a.Name = 'GroupA'
    $b = $s3.Shapes.AddShape(9, 200, 100, 80, 80); $b.Name = 'GroupB'
    $g = $s3.Shapes.Range(@('GroupA', 'GroupB')).Group(); $g.Name = 'Pair'
    $rot = $s3.Shapes.AddShape(1, 350, 60, 160, 40); $rot.Name = 'Rotated90'; $rot.Rotation = 90
    $rot30 = $s3.Shapes.AddShape(5, 350, 240, 160, 40); $rot30.Name = 'Rotated30'; $rot30.Rotation = 30
    $flip = $s3.Shapes.AddShape(33, 560, 60, 100, 50); $flip.Name = 'Flipped'; $flip.Flip(0)
    $c1 = $s3.Shapes.AddShape(1, 60, 320, 80, 40); $c1.Name = 'From'
    $c2 = $s3.Shapes.AddShape(1, 240, 400, 80, 40); $c2.Name = 'To'
    $con = $s3.Shapes.AddConnector(2, 0, 0, 10, 10); $con.Name = 'Wire'
    $con.ConnectorFormat.BeginConnect($c1, 4)
    $con.ConnectorFormat.EndConnect($c2, 2)

    # Slide 4: one picture used twice.
    $s4 = $deck.Slides.Add(4, 12)
    $png = Join-Path $PSScriptRoot '..\doc\objects-input-a.png'
    $p1 = $s4.Shapes.AddPicture([IO.Path]::GetFullPath($png), 0, -1, 60, 60, 120, 90); $p1.Name = 'PictureOne'
    $p2 = $p1.Duplicate(); $p2.Name = 'PictureTwo'; $p2.Left = 300; $p2.Top = 60

    $deck.RemoveDocumentInformation(99)
    $deck.SaveAs((Join-Path $out 'editing.ppt'), 1, 0)
    Write-Output (Join-Path $out 'editing.ppt')
}
finally {
    try { if ($null -ne $deck) { $deck.Close() } }
    finally { if ($null -ne $app) { $app.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } ; [GC]::Collect(); [GC]::WaitForPendingFinalizers() }
}
