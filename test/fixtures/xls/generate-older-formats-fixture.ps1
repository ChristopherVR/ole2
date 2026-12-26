param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-older-formats-fixture.ps1
# workbook-older-formats.xls: formulas, names, formats and links between sheets that Excel 2, 3 and 4 know, and some that they do not.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$m=[Type]::Missing
$app=New-Object -ComObject Excel.Application
try {
 $app.Visible=$false;$app.DisplayAlerts=$false;$app.AutomationSecurity=3;$app.EnableEvents=$false
 $b=$app.Workbooks.Add(); while($b.Worksheets.Count -lt 3){[void]$b.Worksheets.Add()}
 $s=$b.Worksheets.Item(1);$t=$b.Worksheets.Item(2);$u=$b.Worksheets.Item(3)
 $s.Name='Main';$t.Name='Second one';$u.Name='Third'
 1..12|%{$s.Cells.Item($_,1).Value2=[double]($_*1.25);$s.Cells.Item($_,2).Value2=[double]$_;$t.Cells.Item($_,1).Value2="name $_";$t.Cells.Item($_,2).Value2=[double]($_*10)}
 [void]$b.Names.Add('Rate','=0.25');[void]$b.Names.Add('Block',"=Main!`$A`$1:`$B`$5");[void]$b.Names.Add('Names',"='Second one'!`$A`$1:`$B`$12");[void]$s.Names.Add('Loc','=Main!$B$2');[void]$b.Names.Add('Both','=Main!$A$1+Third!$A$1')
 [void]$b.Names.Add('Above','=!A1048576'.Replace('!A1048576','Main!$B$3'))
 $f='=SUM(A1:A12)','=IF(A2>2,"big",IF(A2>1,"mid","small"))','=CHOOSE(2,A2,A3,A4)','=VLOOKUP(3,A1:B12,2)','=VLOOKUP(5,A1:B12,2,FALSE)','=TRUNC(A3/2)','=TRUNC(A3,1)','=SUM(Block)*Rate','=Loc+1','=VLOOKUP("name 3",Names,2,0)','=''Second one''!B4+1','=SUM(''Second one''!B1:B12)','=SUM({1,2;3,4})','=A1&" x "&TEXT(A2,"0.00")','=ROUNDUP(A1,0)','=NORMDIST(1,0,1,TRUE)','=STDEV(A1:A12)','=SUMIF(B1:B12,">3")','=COUNTIF(B1:B12,3)','=CONCATENATE("a","b")','=SUM(Main:Third!A1)','=1/0','=NA()','=A1>1','=NOW()*0+1','=WEEKDAY(A1)','=WEEKDAY(A1,2)','=FIXED(A3,1)','=FIXED(A3,1,TRUE)','=SUM((A1:A2,B3))','=Both','=-A1%+2^3','=OFFSET(A1,1,1)','=INDEX(Block,2,1)','=LINEST(A1:A5,B1:B5)','=MATCH(3,B1:B12,0)','=DGET(A1:B12,2,A1:A2)','=SUM(A1:A2 A2:A3)','=INDIRECT("A3")','=LEFT("hello",2)','=ISERROR(A1)'
 $i=1;foreach($x in $f){$s.Cells.Item($i,4).Formula=$x;$i++}
 $s.Range('F1:F12').Formula='=A1*$B$1+B1'
 $s.Range('G1:G3').FormulaArray='=A1:A3*2'
 $s.Range('I1').Formula='=A1*2'; $s.Range('H2').Value2=[double]4;$s.Range('H3').Value2=[double]6;[void]$s.Range('H1:I3').Table($m,$s.Range('A1'))
 $s.Range('K1').Value2=[double]1.5;$s.Range('K1').NumberFormat='0.000 "kg"';$s.Range('K2').Value2=[double]0.5;$s.Range('K2').NumberFormat='0.0%';$s.Range('K3').Value2=[double]40000;$s.Range('K3').NumberFormat='yyyy-mm-dd';$s.Range('K4').Value2=[double]12.5;$s.Range('K4').NumberFormat='# ?/?';$s.Range('K5').Value2=$true;$s.Range('K6').Value2='wrapped text in a cell';$s.Range('K6').WrapText=$true
 $r=$s.Range('K1');$r.Font.Bold=$true;$r.Font.Color=255;$r=$s.Range('K2');$r.Font.Italic=$true;$r.Font.Size=14;$r=$s.Range('K3');$r.Interior.Color=0x99CCFF;$r=$s.Range('K4');$r.Interior.Pattern=17;$r.Borders.Item(9).LineStyle=1;$r.Borders.Item(9).Weight=-4138;$r.Borders.Item(9).Color=0xFF0000;$r=$s.Range('K5');$r.Borders.LineStyle=1;$r.HorizontalAlignment=-4108;$s.Range('K7').Value2='turned';$s.Range('K7').Orientation=90;$s.Range('K8').Font.Name='Courier New';$s.Range('K8').Value2='courier';$s.Range('K9').Value2='under';$s.Range('K9').Font.Underline=2;$s.Range('K9').VerticalAlignment=-4160
 $s.Columns.Item(2).ColumnWidth=20;$s.Columns.Item(5).Hidden=$true;$s.Rows.Item(3).RowHeight=30;$s.Rows.Item(14).Hidden=$true
 [void]$s.Range('A2').AddComment('A note here')
 $s.Range('A20').Value2="r$([char]0xe9)sum$([char]0xe9)"
 $t.Range('D1').Formula='=Main!A1+Rate';$t.Range('D2').Formula='=SUM(Names)';$t.Range('D3').Formula='=Main!Loc';$t.Range('D4').Formula='=SUM(Block)';$u.Range('A1').Value2=[double]7;$u.Range('B1').Formula='=Main!D1'
 $s.PageSetup.Orientation=2;$s.PageSetup.CenterHeader='Head &P';$s.PageSetup.PrintArea='$A$1:$K$20';$s.PageSetup.PrintTitleRows='$1:$1'
 $s.Activate();[void]$s.Range('B3').Select();$app.ActiveWindow.FreezePanes=$true;$app.ActiveWindow.DisplayGridlines=$false
 $b.CheckCompatibility=$false
 $b.SaveAs((Join-Path $out "workbook-older-formats.xls"),56);$b.Close($false)
} finally { $app.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
