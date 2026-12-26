param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-preview-fixture.ps1
# workbook-preview.xls: conditional formats on the first sheet, shapes and a picture on the second.
# Prints what Excel shows of the rules: the colour of each cell, and whether its text is bold.
# preset-outlines.json holds points on the outlines of preset shapes, measured in points from the upper left corner of the
# shape in what Excel 16 printed to PDF: size, adjustments, points.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$app=$null;$m=[Type]::Missing
Add-Type -AssemblyName System.Drawing
$work=Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid());[void](New-Item -ItemType Directory $work)
$bitmap=New-Object Drawing.Bitmap 40,24;$g=[Drawing.Graphics]::FromImage($bitmap);$g.Clear('SteelBlue');$g.FillRectangle([Drawing.Brushes]::Gold,0,0,20,12);$g.Dispose()
$bitmap.Save("$work/p.jpg",[Drawing.Imaging.ImageFormat]::Jpeg);$bitmap.Dispose()
$pink=0xCEC7FF;$green=0xCEEFC6
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false;$app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Add(-4167);$sheet=$book.Worksheets.Item(1);$sheet.Name='Rules'
    $numbers=4,9,1,7,3,10,6,2;$mixed='1',$null,'ab','-1','TRUE','0','=""',"'12"
    for($c=1;$c -le 14;$c++){for($r=0;$r -lt 8;$r++){$v=if($c -in 5,6,7,8,9){$mixed[$r]}else{$numbers[$r]};if($null -ne $v){$sheet.Cells.Item($r+1,$c).Formula=[string]$v}}}
    function Rules($c){,$sheet.Range($sheet.Cells.Item(1,$c),$sheet.Cells.Item(8,$c)).FormatConditions}
    function Look($rule,$color){$rule.Interior.Color=$color;$rule.Font.Bold=$true;$rule.StopIfTrue=$false}
    $s=(Rules 1).AddColorScale(3);$i=1;foreach($rgb in 0x6B69F8,0x84EBFF,0x7BBE63){$s.ColorScaleCriteria.Item($i).FormatColor.Color=$rgb;$i++}
    $s=(Rules 2).AddDatabar();$s.BarColor.Color=0xC68E63
    $s=(Rules 3).AddIconSetCondition();$s.IconSet=$book.IconSets.Item(4)
    $s=(Rules 4).AddIconSetCondition();$s.IconSet=$book.IconSets.Item(17);$s.ShowIconOnly=$true
    Look ((Rules 5).Add(1,1,'=-1','=1')) $pink
    Look ((Rules 6).Add(1,4,'=0')) $pink
    Look ((Rules 7).Add(1,7,'=0')) $green
    Look ((Rules 8).Add(9,$m,$m,$m,'b',3)) $pink
    $s=(Rules 9).AddUniqueValues();$s.DupeUnique=1;Look $s $pink
    $s=(Rules 10).AddTop10();$s.Rank=3;Look $s $pink
    $s=(Rules 11).AddAboveAverage();$s.AboveBelow=1;Look $s $green
    [void]$sheet.Activate();[void]$sheet.Range('L1').Select()
    Look ((Rules 12).Add(2,$m,'=MOD(L1,2)=K1*0+1')) $pink
    $s=(Rules 13).Add(1,5,'=5');Look $s $pink;$s.StopIfTrue=$true
    $s=(Rules 13).Add(1,5,'=2');Look $s $green;$s.Font.Bold=$false;$s.Font.Italic=$true
    $s=(Rules 14).Add(1,5,'=8');Look $s $green
    $s=(Rules 14).AddColorScale(2);$s.ColorScaleCriteria.Item(1).FormatColor.Color=0xFFFFFF;$s.ColorScaleCriteria.Item(2).FormatColor.Color=0x0000FF
    $shapes=$book.Worksheets.Add($m,$sheet);$shapes.Name='Shapes'
    $a=$shapes.Shapes.AddShape(52,10,10,80,50);$a.TextFrame.Characters().Text='Go';$a.Fill.ForeColor.RGB=0x66CCFF
    $a=$shapes.Shapes.AddShape(100,110,10,60,50);$a.Adjustments.Item(1)=0.3;$a.Fill.ForeColor.RGB=0x66CCFF;$a.Rotation=30
    $a=$shapes.Shapes.AddShape(14,190,10,60,50);$a.Fill.ForeColor.RGB=0x3366FF
    $a=$shapes.Shapes.AddPicture("$work/p.jpg",0,-1,10,170,80,48);$a.Rotation=90
    $a=$shapes.Shapes.AddShape(1,60,180,60,40);$a.Fill.ForeColor.RGB=0xC0C0C0;$a.Fill.Transparency=0.5
    foreach($c in 5..14){$letter=[string][char](64+$c);"$letter "+((1..8|%{$d=$sheet.Cells.Item($_,$c).DisplayFormat;if($d.Interior.Pattern -eq -4142){'-'}else{$v=[int]$d.Interior.Color;$rgb='{0:X2}{1:X2}{2:X2}' -f ($v -band 255),(($v -shr 8) -band 255),($v -shr 16);$rgb+$(if($d.Font.Bold){'b'}else{''})}}) -join ' ')}
    foreach($c in 1){'A '+((1..8|%{$v=[int]$sheet.Cells.Item($_,$c).DisplayFormat.Interior.Color;'{0:X2}{1:X2}{2:X2}' -f ($v -band 255),(($v -shr 8) -band 255),($v -shr 16)}) -join ' ')}
    [void]$sheet.Activate()
    $file=Join-Path $out 'workbook-preview.xls';if(Test-Path $file){Remove-Item $file}
    $book.CheckCompatibility=$false;$book.RemovePersonalInformation=$true
    $book.SaveAs($file,56);$book.Close($false)
} finally { if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)};Remove-Item -Recurse -Force $work }
