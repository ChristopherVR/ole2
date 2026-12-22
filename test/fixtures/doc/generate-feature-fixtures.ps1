# Makes form-fields.doc, objects-graph.doc, table-styles.doc, tracked-changes.doc, tracked-formatting.doc, template-autotext.dot and the field-*.doc
# files with an installed Word; field-*.txt lists the instructions.
# Word writes the user name into some of them: check for it before adding a file here.
# -WithExcel also makes ../protected/word-objects.doc, which starts Excel.
param([Parameter(Mandatory)][string]$OutDir,[switch]$WithExcel)
$word=New-Object -ComObject Word.Application
$word.Visible=$false
$word.DisplayAlerts=0
$word.AutomationSecurity=3
function Save-Document($doc,$name,$format){ $doc.SaveAs([ref]"$OutDir\$name",[ref]$format); $doc.Close($false) }
function T($d,$st,$r,$c){ $rg=$d.Range($d.Content.End-1,$d.Content.End-1); $rg.InsertAfter("x`r"); $rg=$d.Range($d.Content.End-1,$d.Content.End-1); $t=$d.Tables.Add($rg,$r,$c); $t.Style=$st; for($i=1;$i -le $r;$i++){for($j=1;$j -le $c;$j++){$t.Cell($i,$j).Range.Text="$i$j"}}; $t }
function New-Fields($List,$Name,$Columns,$Cells){
 $d=$word.Documents.Add(); $d.SetCompatibilityMode(11)
 $p=$d.BuiltInDocumentProperties; function SetP($n,$v){ [void][System.__ComObject].InvokeMember('Value','SetProperty',$null,[System.__ComObject].InvokeMember('Item','GetProperty',$null,$p,@($n)),@($v)) }
 SetP 'Title' 'my doc title'; SetP 'Author' 'Test User'; SetP 'Subject' 'A subject'; SetP 'Keywords' 'k1 k2'; SetP 'Comments' 'A comment'; SetP 'Company' 'ACME'
 $cp=$d.CustomDocumentProperties; function AddP($n,$t,$v){ [void][System.__ComObject].InvokeMember('Add','InvokeMethod',$null,$cp,@($n,$false,$t,$v)) }
 AddP 'MyText' 4 'hello'; AddP 'MyNumber' 1 42; AddP 'MyDate' 3 ([datetime]'2025-03-04'); AddP 'MyBool' 2 $true
 [void]$d.Variables.Add('v1','varval')
 $lines=Get-Content $List -Encoding utf8; $d.Content.Text="12 hello big World`r" + (($lines | % { "x: " }) -join "`r")
 [void]$d.Bookmarks.Add('num1',$d.Range(0,2)); [void]$d.Bookmarks.Add('word1',$d.Range(3,18)); [void]$d.Bookmarks.Add('para',$d.Paragraphs.Item(1).Range)
 $i=1; foreach($l in $lines){ $i++; $r=$d.Paragraphs.Item($i).Range; $r=$d.Range($r.End-1,$r.End-1); [void]$d.Fields.Add($r,-1,$l,$false) }
 $end=$d.Content.End-1; $d.Range($end,$end).InsertAfter("`rtable`r"); $t=$d.Tables.Add($d.Paragraphs.Item($d.Paragraphs.Count).Range,6,$Columns)
 $k=0; foreach($c in $t.Range.Cells){ $v=$Cells[$k]; $k++; if($v.StartsWith('=')){ $r=$c.Range; $r=$d.Range($r.Start,$r.Start); [void]$d.Fields.Add($r,-1,$v,$false) } elseif($v){ $c.Range.Text=$v } }
 [void]$d.Bookmarks.Add('two',$d.Range($d.Paragraphs.Item(3).Range.Start,$d.Paragraphs.Item(4).Range.Start+2)); $r=$d.Paragraphs.Item(2).Range; [void]$d.Bookmarks.Add('fldb',$d.Range($r.Start,$r.End-1))
 [void]$d.Fields.Update()
 Save-Document $d $Name 0
}
try{
 $d=$word.Documents.Add(); $d.Content.Text="Text: `rCheck: `rDrop: `rEnd"
  $r=$d.Paragraphs.Item(3).Range; [void]$r.MoveEnd(1,-1); $r.Collapse(0); $f=$d.FormFields.Add($r,83); $f.Name='Drop1'; [void]$f.DropDown.ListEntries.Add('one'); [void]$f.DropDown.ListEntries.Add('two'); [void]$f.DropDown.ListEntries.Add('three'); try{$f.DropDown.Default=2}catch{"dd $_"}; try{$f.DropDown.Value=3}catch{"dv $_"};
  $f.OwnStatus=$true; $f.StatusText='stat'; $f.OwnHelp=$true; $f.HelpText='helpme'
  $r=$d.Paragraphs.Item(2).Range; [void]$r.MoveEnd(1,-1); $r.Collapse(0); $f=$d.FormFields.Add($r,71); $f.Name='Check1'; $f.CheckBox.Default=$true; $f.CheckBox.Value=$false; $f.CheckBox.AutoSize=$false; $f.CheckBox.Size=14; $f.CalculateOnExit=$true
  $r=$d.Paragraphs.Item(1).Range; [void]$r.MoveEnd(1,-1); $r.Collapse(0); $f=$d.FormFields.Add($r,70); $f.Name='Text1'; try{$f.TextInput.EditType(0,'deflt','')}catch{"et $_"}; try{$f.TextInput.Width=20}catch{"w $_"}; $f.Result='HELLO'; try{$f.EntryMacro='Mac1'}catch{"em"}
 Save-Document $d 'form-fields.doc' 0

 $mi=[Type]::Missing
 $d=$word.Documents.Add(); $d.Content.Text='Before after'; [void]$d.InlineShapes.AddOLEObject('MSGraph.Chart.8',$mi,$false,$false,$mi,$mi,$mi,$d.Range(7,7)); Save-Document $d 'objects-graph.doc' 0
 if($WithExcel){ $d=$word.Documents.Add(); $d.Content.Text='Before after'; [void]$d.InlineShapes.AddOLEObject('Excel.Sheet.8',$mi,$false,$false,$mi,$mi,$mi,$d.Range(7,7)); $d.Password='secret'; Save-Document $d 'word-objects.doc' 0 }

 $d=$word.Documents.Add(); $d.SetCompatibilityMode(11); 
 $s=$d.Styles.Add('Rich',3); $t=$s.Table
 foreach($b in -1,-2,-3,-4,-5,-6){ $t.Borders.Item($b).LineStyle=1; $t.Borders.Item($b).LineWidth=4; $t.Borders.Item($b).Color=128 }
 $t.Shading.BackgroundPatternColor=0xF0F0F0; $t.TopPadding=3; $t.LeftPadding=8; $t.RowStripe=1; $t.ColumnStripe=1
 $n=0; foreach($k in 0..11){ $c=$t.Condition($k); $c.Shading.BackgroundPatternColor=(0x100000*($k+1)+0x40); $c.Font.Bold=($k%2) }
 $t.Condition(0).Borders.Item(-3).LineStyle=7; $t.Condition(0).Borders.Item(-3).Color=255; $t.Condition(0).Font.Color=0xFFFFFF; $t.Condition(0).ParagraphFormat.Alignment=1
 $t.Condition(2).Borders.Item(-5).LineStyle=1; $t.Condition(2).Borders.Item(-6).LineStyle=3
 $s.ParagraphFormat.SpaceAfter=0; $s.Font.Size=9
 $x=T $d 'Rich' 4 4; $x.ApplyStyleLastRow=$true; $x.ApplyStyleLastColumn=$true
 $x=T $d 'Rich' 3 3; $x.ApplyStyleHeadingRows=$false; $x.ApplyStyleFirstColumn=$false; $x.ApplyStyleRowBands=$false; $x.ApplyStyleColumnBands=$true
 $x=T $d 'Table Classic 1' 3 3
 Save-Document $d 'table-styles.doc' 0

 $d=$word.Documents.Add(); $d.SetCompatibilityMode(11); $d.Content.Text="Alpha beta gamma delta`rSecond paragraph here`rThird one`rFourth one`rLast"
 $t=$d.Tables.Add($d.Paragraphs.Item(4).Range,3,2); $k=0; foreach($c in $t.Range.Cells){ $k++; $c.Range.Text="c$k" }
 $d.TrackRevisions=$true
 $d.Range(6,10).Text='BETA'; $d.Range(0,5).Font.Bold=1; $d.Paragraphs.Item(2).Alignment=1
 $r=$d.Paragraphs.Item(2).Range; $d.Range($r.End-6,$r.End-1).Delete() | out-null
 $d.Paragraphs.Item(1).Range.InsertAfter('') ; $d.Range(2,2).InsertAfter("X`rY")

 $t=$d.Tables.Item(1); $t.Rows.Item(2).Delete(); [void]$t.Rows.Add(); $t.Cell(1,1).Range.Text='new'; 
 $d.Paragraphs.Item(3).Range.Delete() | out-null
 $d.PageSetup.LeftMargin=100
 $fn=$d.Footnotes.Add($d.Range(1,1)); $fn.Range.Text='note text'
Save-Document $d 'tracked-changes.doc' 0
 $d=$word.Documents.Add(); $d.SetCompatibilityMode(11); $d.Content.Text="Style change`rReset bold`rCentre reset`rClear size`rIndent`rTabs`rLast"
 $d.Paragraphs.Item(2).Range.Font.Bold=1; $d.Paragraphs.Item(3).Alignment=1; $d.Paragraphs.Item(4).Range.Font.Size=20; $d.Paragraphs.Item(4).Range.Font.Color=255
 $d.TrackRevisions=$true
 $d.Paragraphs.Item(1).Style=-2
 $d.Paragraphs.Item(2).Range.Font.Reset(); $d.Paragraphs.Item(3).Reset(); $d.Paragraphs.Item(4).Range.Font.Reset(); $d.Paragraphs.Item(5).LeftIndent=36
 [void]$d.Paragraphs.Item(6).TabStops.Add(100); $d.Paragraphs.Item(7).Range.ListFormat.ApplyBulletDefault()
 Save-Document $d 'tracked-formatting.doc' 0

 $d=$word.Documents.Add(); $d.Content.Text='Template text'
 $d.SaveAs([ref]"$OutDir\template-autotext.dot",[ref]1)
 $own=$word.Templates | Where-Object { $_.FullName -eq $d.FullName }
 $s=$word.Documents.Add(); $s.Content.Text="Dear Sir or Madam,`rBold words here`rLast"; $s.Paragraphs.Item(2).Range.Font.Bold=1
 [void]$own.AutoTextEntries.Add('greet',$s.Range(0,18)); [void]$own.AutoTextEntries.Add('Bold para',$s.Paragraphs.Item(2).Range); [void]$own.AutoTextEntries.Add('alpha',$s.Range(0,4))
 $d.Saved=$false; $d.Save(); $s.Close($false); $d.Close($false)

 $cells=@('Head','x','5','=SUM(LEFT)','10','1,000.50','abc','=SUM(LEFT)','20','(5)','','=AVERAGE(A2:B3)','','$7','3 4','=A2*2+B2','30','2','8%','=COUNT(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(A1:A5,B4)')
 New-Fields "$PSScriptRoot\field-results.txt" 'field-results.doc' 4 $cells
 $cells=@('Head','5','','(5)','abc','$3','1/2','2 apples','3.5','12-3',([string][char]0x20ac+'5'),'5%','1,5','7','1','2','3','4','5','6','7','8','9','10','11','12','13','14','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=COUNT(ABOVE)','=COUNT(ABOVE)','=COUNT(ABOVE)','=COUNT(ABOVE)','=COUNT(ABOVE)','=COUNT(ABOVE)','=COUNT(ABOVE)','=COUNT(ABOVE)','=COUNT(ABOVE)','=COUNT(ABOVE)','=COUNT(ABOVE)','=COUNT(ABOVE)','=COUNT(ABOVE)','=COUNT(ABOVE)','=SUM(A1)','=SUM(B1)','=SUM(C1)','=SUM(D1)','=SUM(E1)','=SUM(F1)','=SUM(G1)','=SUM(H1)','=SUM(I1)','=SUM(J1)','=SUM(K1)','=SUM(L1)','=SUM(M1)','=SUM(N1)','=COUNT(A1:A1)','=COUNT(B1:B1)','=COUNT(C1:C1)','=COUNT(D1:D1)','=COUNT(E1:E1)','=COUNT(F1:F1)','=COUNT(G1:G1)','=COUNT(H1:H1)','=COUNT(I1:I1)','=COUNT(J1:J1)','=COUNT(K1:K1)','=COUNT(L1:L1)','=COUNT(M1:M1)','=COUNT(N1:N1)')
 New-Fields "$PSScriptRoot\field-formats.txt" 'field-formats.doc' 14 $cells
 $cells=@('5','5','5','5','5','5','5','','a','1','1','5kg','1','','4','','abc','x','4','4','abc','4','4','-5','2','2','1.250','','','4','4','y','(5)','3 4','4','5','5','2','=1+1','$3','2','','3','','3','z','','','abc','6','6','3','x','1.5','2%','','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(ABOVE)','=SUM(LEFT)','','','','','','','','','','','','','','')
 New-Fields "$PSScriptRoot\field-tables.txt" 'field-tables.doc' 14 $cells
}finally{ $word.Quit($false) }
