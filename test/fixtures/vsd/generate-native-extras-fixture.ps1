# Regenerates native-extras.vsd with a new invisible Visio: shapes glued to guides, shapes that read
# each other, hyperlinks, comments and a container. Synthetic content only; bytes differ between runs.
param([Parameter(Mandatory)][string]$SavePath)
$ErrorActionPreference='Stop'
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
try{$app.Visible=$false;$app.EventsEnabled=$false;$app.AlertResponse=7
$doc=$app.Documents.Add('');$page=$doc.Pages.Item(1);$page.NameU='Guides'
$h=$page.AddGuide(2,0,5);$v=$page.AddGuide(3,4,0)
$both=$page.DrawRectangle(1,1,3,2);$both.CellsU('AlignMiddle').GlueTo($h.CellsU('PinY'));$both.CellsU('AlignLeft').GlueTo($v.CellsU('PinX'))
$top=$page.DrawRectangle(5,1,7,2);$top.CellsU('AlignTop').GlueTo($h.CellsU('PinY'))
$page=$doc.Pages.Add();$page.NameU='References'
$a=$page.DrawRectangle(1,1,3,2);$b=$page.DrawRectangle(5,1,7,2)
$b.CellsU('Width').FormulaU="Sheet.$($a.ID)!Width*1.5";[void]$b.AddNamedRow(242,'Name',0);$b.CellsU('User.Name').FormulaU="Sheet.$($a.ID)!Height+Width"
$page=$doc.Pages.Add();$page.NameU='Links and comments'
$a=$page.DrawRectangle(1,1,3,2);$b=$page.DrawRectangle(5,1,7,2)
$l=$a.Hyperlinks.Add();$l.Name='Site';$l.Description='Example';$l.Address='https://example.invalid/a'
$l=$a.Hyperlinks.Add();$l.Name='Quoted';$l.Address='https://example.invalid/?q="x"';$l.SubAddress='part';$l.ExtraInfo='a=1';$l.Frame='main';$l.NewWindow=1;$l.IsDefaultLink=1
$a.CellsU('Hyperlink.Quoted.SortKey').FormulaU='"k9"'
$l=$page.PageSheet.Hyperlinks.Add();$l.Name='OnPage';$l.Address='https://example.invalid/page'
foreach($c in @(@($a,'First'),@($b,'Second'),@($page.PageSheet,'Page'),@($a,'Third "quoted"'))){[void]$c[0].Comments.Add($c[1])}
$page=$doc.Pages.Add();$page.NameU='Container'
$a=$page.DrawRectangle(2,2,3,3);$b=$page.DrawRectangle(5,5,6,6)
$k=$page.DrawRectangle(1,1,7,7)
[void]$k.AddNamedRow(242,'msvStructureType',0);$k.CellsU('User.msvStructureType').FormulaU='"Container"'
$k.ContainerProperties.AddMember($a,0);$k.ContainerProperties.AddMember($b,0)
"container $($k.ID), members $($k.ContainerProperties.GetMemberShapes(0) -join ',')"
"comment author $($doc.Pages.Item(3).Comments.Item(1).AuthorName)"
$doc.Title='Owned guide, link, comment and container fixture';$doc.Creator='Fixture Author';$doc.Company='Fixture Organization'
$doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($SavePath),0)
}catch{"line $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim()) => $($_.Exception.Message)"}
finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
