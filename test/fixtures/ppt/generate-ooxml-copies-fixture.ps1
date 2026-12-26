# Creates ooxml-copies.ppt with PowerPoint 16: shapes whose look the binary format
# cannot express, so that PowerPoint keeps an OOXML copy of them. The SmartArt has a
# small layout of its own, written here. All content is neutral and synthetic.
# Usage: pwsh -STA -NoProfile -File generate-ooxml-copies-fixture.ps1 [output path]
param([string]$Output = (Join-Path $PSScriptRoot 'ooxml-copies.ppt'))
$ErrorActionPreference = 'Stop'
$Output = [IO.Path]::GetFullPath($Output)
$work = Join-Path ([IO.Path]::GetTempPath()) ("ooxml-copies-" + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $work)
$pptx = Join-Path $work 'source.pptx'
$png = Join-Path $work 'picture.png'
# A picture of 2 by 2 pixels: red, green, blue, yellow.
[IO.File]::WriteAllBytes($png, [Convert]::FromBase64String('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFElEQVR4nGP8z8DAwMDAxMDAwMAAAAwGAQH9e4b3AAAAAElFTkSuQmCC'))

function Add-Part($zip, [string]$name, [string]$text) {
  $entry = $zip.CreateEntry($name)
  $writer = [IO.StreamWriter]::new($entry.Open(), [Text.UTF8Encoding]::new($false))
  try { $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $text) } finally { $writer.Dispose() }
}
function Edit-Part($zip, [string]$name, [scriptblock]$change) {
  $entry = $zip.GetEntry($name)
  $reader = [IO.StreamReader]::new($entry.Open()); $text = $reader.ReadToEnd(); $reader.Dispose()
  $entry.Delete()
  $writer = [IO.StreamWriter]::new($zip.CreateEntry($name).Open(), [Text.UTF8Encoding]::new($false))
  try { $writer.Write((& $change $text)) } finally { $writer.Dispose() }
}
function Add-Diagram([string]$path, [string]$slide) {
  Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
  $ns = 'xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  $node = { param($id, $text) "<dgm:pt modelId=`"$id`"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang=`"en-US`"/><a:t>$text</a:t></a:r></a:p></dgm:t></dgm:pt>" }
  $trans = { param($id, $type, $cxn) "<dgm:pt modelId=`"$id`" type=`"$type`" cxnId=`"$cxn`"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang=`"en-US`"/></a:p></dgm:t></dgm:pt>" }
  $empty = '<dgm:dataModel><dgm:ptLst><dgm:pt modelId="0" type="doc"/></dgm:ptLst><dgm:cxnLst/><dgm:bg/><dgm:whole/></dgm:dataModel>'
  $zip = [IO.Compression.ZipFile]::Open($path, 'Update')
  try {
    Add-Part $zip 'ppt/diagrams/data1.xml' ("<dgm:dataModel $ns><dgm:ptLst><dgm:pt modelId=`"1`" type=`"doc`"><dgm:prSet loTypeId=`"urn:ole2-fixture:layout`" loCatId=`"list`" qsTypeId=`"urn:ole2-fixture:style`" qsCatId=`"simple`" csTypeId=`"urn:ole2-fixture:colors`" csCatId=`"accent1`"/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang=`"en-US`"/></a:p></dgm:t></dgm:pt>" +
      (& $node 2 'First block') + (& $trans 3 'parTrans' 5) + (& $trans 4 'sibTrans' 5) + (& $node 6 'Second block') + (& $trans 7 'parTrans' 9) + (& $trans 8 'sibTrans' 9) +
      '</dgm:ptLst><dgm:cxnLst><dgm:cxn modelId="5" srcId="1" destId="2" srcOrd="0" destOrd="0" parTransId="3" sibTransId="4"/><dgm:cxn modelId="9" srcId="1" destId="6" srcOrd="1" destOrd="0" parTransId="7" sibTransId="8"/></dgm:cxnLst><dgm:bg/><dgm:whole/></dgm:dataModel>')
    Add-Part $zip 'ppt/diagrams/layout1.xml' "<dgm:layoutDef $ns uniqueId=`"urn:ole2-fixture:layout`"><dgm:title val=`"Blocks`"/><dgm:desc val=`"`"/><dgm:catLst><dgm:cat type=`"list`" pri=`"400`"/></dgm:catLst><dgm:sampData>$empty</dgm:sampData><dgm:styleData>$empty</dgm:styleData><dgm:clrData>$empty</dgm:clrData><dgm:layoutNode name=`"diagram`"><dgm:varLst/><dgm:alg type=`"snake`"/><dgm:shape r:blip=`"`"><dgm:adjLst/></dgm:shape><dgm:presOf/><dgm:constrLst><dgm:constr type=`"w`" for=`"ch`" forName=`"node`" refType=`"w`"/><dgm:constr type=`"h`" for=`"ch`" forName=`"node`" refType=`"w`" refFor=`"ch`" refForName=`"node`" fact=`"0.6`"/></dgm:constrLst><dgm:ruleLst/><dgm:forEach name=`"nodes`" axis=`"ch`" ptType=`"node`"><dgm:layoutNode name=`"node`"><dgm:varLst/><dgm:alg type=`"tx`"/><dgm:shape type=`"rect`" r:blip=`"`"><dgm:adjLst/></dgm:shape><dgm:presOf axis=`"desOrSelf`" ptType=`"node`"/><dgm:constrLst/><dgm:ruleLst/></dgm:layoutNode></dgm:forEach></dgm:layoutNode></dgm:layoutDef>"
    $label = '<a:lnRef idx="2"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef>'
    $scene = '<dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d>'
    Add-Part $zip 'ppt/diagrams/quickStyle1.xml' "<dgm:styleDef $ns uniqueId=`"urn:ole2-fixture:style`"><dgm:title val=`"`"/><dgm:desc val=`"`"/><dgm:catLst><dgm:cat type=`"simple`" pri=`"10100`"/></dgm:catLst>$scene<dgm:styleLbl name=`"node1`">$scene<dgm:sp3d/><dgm:txPr/><dgm:style>$label</dgm:style></dgm:styleLbl></dgm:styleDef>"
    Add-Part $zip 'ppt/diagrams/colors1.xml' "<dgm:colorsDef $ns uniqueId=`"urn:ole2-fixture:colors`"><dgm:title val=`"`"/><dgm:desc val=`"`"/><dgm:catLst><dgm:cat type=`"accent1`" pri=`"11200`"/></dgm:catLst><dgm:styleLbl name=`"node1`"><dgm:fillClrLst><a:schemeClr val=`"accent1`"/></dgm:fillClrLst><dgm:linClrLst><a:schemeClr val=`"lt1`"/></dgm:linClrLst><dgm:effectClrLst/><dgm:txLinClrLst/><dgm:txFillClrLst/><dgm:txEffectClrLst/></dgm:styleLbl></dgm:colorsDef>"
    $parts = @(@('Data', 'data', 'dm'), @('Layout', 'layout', 'lo'), @('QuickStyle', 'quickStyle', 'qs'), @('Colors', 'colors', 'cs'))
    Edit-Part $zip '[Content_Types].xml' { param($text) $text.Replace('</Types>', (($parts | ForEach-Object { $kind = if ($_[1] -eq 'quickStyle') { 'Style' } else { $_[0] }; "<Override PartName=`"/ppt/diagrams/$($_[1])1.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.drawingml.diagram$kind+xml`"/>" }) -join '') + '</Types>') }
    Edit-Part $zip "ppt/slides/_rels/$slide.xml.rels" { param($text) $text.Replace('</Relationships>', (($parts | ForEach-Object { "<Relationship Id=`"rIdDiagram$($_[2])`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagram$($_[0])`" Target=`"../diagrams/$($_[1])1.xml`"/>" }) -join '') + '</Relationships>') }
    Edit-Part $zip "ppt/slides/$slide.xml" { param($text) $text.Replace('</p:spTree>', '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="90" name="Diagram"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="1270000" y="1270000"/><a:ext cx="5080000" cy="2540000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:dm="rIdDiagramdm" r:lo="rIdDiagramlo" r:qs="rIdDiagramqs" r:cs="rIdDiagramcs"/></a:graphicData></a:graphic></p:graphicFrame></p:spTree>') }
  } finally { $zip.Dispose() }
}

if (@(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count) { throw 'Close PowerPoint first.' }
$app = $null; $deck = $null
try {
  $app = New-Object -ComObject PowerPoint.Application
  $app.AutomationSecurity = 3; $app.DisplayAlerts = 1
  $deck = $app.Presentations.Add(0)
  $deck.PageSetup.SlideWidth = 720; $deck.PageSetup.SlideHeight = 540
  $slide = $deck.Slides.Add(1, 12)
  function Add-Block([int]$type, [single]$x, [single]$y, [string]$name, [string]$text) {
    $shape = $slide.Shapes.AddShape($type, $x, $y, 150, 70); $shape.Name = $name
    if ($text) { $shape.TextFrame.TextRange.Text = $text }
    $shape
  }
  $glow = Add-Block 1 20 20 'Glow' 'Glow text'; $glow.Glow.Radius = 8
  $reflect = Add-Block 9 200 20 'Reflection' 'Reflected'; $reflect.Reflection.Type = 5
  $turned = Add-Block 33 380 20 'Turned' 'Turned text'; $turned.Glow.Radius = 6; $turned.Rotation = 330
  $fade = Add-Block 1 20 130 'Gradient' 'See through'; $fade.Fill.TwoColorGradient(1, 1); $fade.Fill.GradientStops.Item(1).Transparency = 0.4
  $fade.ActionSettings(1).Hyperlink.Address = 'https://example.com/shape'
  $star = Add-Block 92 200 130 'Star' ''; $star.Fill.TwoColorGradient(1, 1); $star.Fill.GradientStops.Item(2).Transparency = 0.5
  $picture = $slide.Shapes.AddPicture($png, 0, -1, 380, 130, 100, 70); $picture.Name = 'Picture'; $picture.Glow.Radius = 6
  $soft = $slide.Shapes.AddPicture($png, 0, -1, 540, 130, 100, 70); $soft.Name = 'Rounded picture'; $soft.AutoShapeType = 5; $soft.Line.Visible = -1; $soft.PictureFormat.Brightness = 0.6
  $line = $slide.Shapes.AddConnector(1, 20, 240, 200, 270); $line.Name = 'Line'; $line.Glow.Radius = 4
  $a = Add-Block 1 260 240 'Member' 'Member text'; $a.Glow.Radius = 5
  $b = Add-Block 1 430 240 'Plain member' 'Plain text'
  $slide.Shapes.Range(@('Member', 'Plain member')).Group().Name = 'Group'
  $columns = $slide.Shapes.AddTextbox(1, 20, 340, 300, 60); $columns.Name = 'Columns'; $columns.TextFrame.TextRange.Text = 'Text in two columns'; $columns.TextFrame2.Column.Number = 2
  $title = $deck.Slides.Add(2, 2)
  $title.Shapes(1).TextFrame.TextRange.Text = 'Title text'; $title.Shapes(1).Glow.Radius = 5
  $title.Shapes(2).TextFrame.TextRange.Text = "First`rSecond"
  $table = $deck.Slides.Add(3, 12).Shapes.AddTable(3, 3, 50, 50, 400, 200); $table.Name = 'Table'
  $table.Table.Cell(1, 1).Shape.TextFrame.TextRange.Text = 'Head'
  $table.Table.Cell(2, 1).Shape.TextFrame.TextRange.Text = 'One'
  $table.Table.Cell(2, 2).Shape.TextFrame.TextRange.Text = 'Two'
  $table.Table.Cell(3, 2).Merge($table.Table.Cell(3, 3))
  [void]$deck.Slides.Add(4, 12)
  $deck.RemoveDocumentInformation(99)
  $deck.SaveAs($pptx, 24); $deck.Close(); $deck = $null
  Add-Diagram $pptx 'slide4'
  $deck = $app.Presentations.Open($pptx, 0, 0, 0)
  $deck.RemoveDocumentInformation(99)
  $deck.SaveCopyAs($Output, 1)
} finally {
  if ($deck) { $deck.Saved = -1; $deck.Close() }
  if ($app) { $app.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  Remove-Item -Recurse -Force $work
}
