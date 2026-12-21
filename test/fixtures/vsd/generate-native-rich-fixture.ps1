# Regenerates native-rich.vsd with a new invisible Visio: text runs, tabs, a field, line/fill cells,
# styles, layers, every geometry row type, a picture, a guide, a group, a master and its instances.
# Synthetic content only. Visio stamps times and heap values, so bytes differ between runs.
param([Parameter(Mandatory)][string]$SavePath)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
Add-Type -TypeDefinition 'using System;using System.Runtime.InteropServices;public static class RichOwned{[DllImport("user32.dll")]public static extern uint GetWindowThreadProcessId(IntPtr h,out uint p);}'
$save=[IO.Path]::GetFullPath($SavePath)
$png=Join-Path ([IO.Path]::GetTempPath()) ('ole2-vsd-'+[Guid]::NewGuid().ToString('N')+'.png')
$bitmap=New-Object System.Drawing.Bitmap 6,4
for($x=0;$x -lt 6;$x++){for($y=0;$y -lt 4;$y++){$bitmap.SetPixel($x,$y,[System.Drawing.Color]::FromArgb(255,$x*40,$y*60,128))}}
$bitmap.Save($png,[System.Drawing.Imaging.ImageFormat]::Png);$bitmap.Dispose()
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
try{
    $app.Visible=$false;$app.EventsEnabled=$false;$app.AlertResponse=7
    $doc=$app.Documents.Add('');$page=$doc.Pages.Item(1);$page.NameU='Rich'
    $style=$doc.Styles.Add('Owned accent','Normal',$true,$true,$true)
    $style.CellsU('LineColor').FormulaU='RGB(10,20,30)';$style.CellsU('LineWeight').FormulaU='3 pt';$style.CellsU('FillForegnd').FormulaU='RGB(200,210,220)';$style.CellsU('Char.Size').FormulaU='14 pt'

    # 1: character and paragraph runs
    $runs=$page.DrawRectangle(1,8,4,10);$runs.NameU='Runs';$runs.Text="Plain bold red`nSecond right`nThird"
    $c=$runs.Characters;$c.Begin=6;$c.End=10;$c.CharProps(2)=1
    $c=$runs.Characters;$c.Begin=11;$c.End=14;$c.CharProps(1)=2;$c.CharProps(7)=18;$c.CharProps(2)=6
    $c=$runs.Characters;$c.Begin=15;$c.End=27;$c.ParaProps(6)=2
    # 2: literal line and fill cells, literal transform
    $box=$page.DrawRectangle(5,8,7,9);$box.NameU='Box';$box.Text='Box'
    foreach($e in @(@('LineWeight','2 pt'),@('LineColor','RGB(255,0,0)'),@('LinePattern','2'),@('LineCap','1'),@('Rounding','0.1 in'),@('BeginArrow','4'),@('EndArrow','5'),@('FillForegnd','RGB(0,128,255)'),@('FillBkgnd','RGB(1,2,3)'),@('FillPattern','2'),@('FillForegndTrans','50%'),@('LeftMargin','0.2 in'),@('VerticalAlign','0'))){$box.CellsU($e[0]).FormulaU=$e[1]}
    # 3: style only
    $styled=$page.DrawRectangle(5,6,7,7);$styled.NameU='Styled';$styled.Text='Styled';$styled.Style='Owned accent'
    # 4..9: curves
    [double[]]$xy=1,6,2,7,3,6,4,7
    $spline=$page.DrawSpline($xy,0.01,0);$spline.NameU='Spline'
    $poly=$page.DrawPolyline([double[]](1,4,2,5,3,4,4,5),0);$poly.NameU='Polyline'
    $nurbs=$page.DrawBezier([double[]](1,2,2,3,3,2,4,3),3,0);$nurbs.NameU='Nurbs'
    $arc=$page.DrawArcByThreePoints(5,4,6,4,5.5,4.4);$arc.NameU='EllipticalArc'
    $oval=$page.DrawOval(6.5,4,7.5,5);$oval.NameU='Oval'
    $manual=$page.DrawRectangle(5,2,7,3);$manual.NameU='Manual'
    $manual.DeleteSection(10);[void]$manual.AddSection(10);[void]$manual.AddRow(10,0,137)
    [void]$manual.AddRow(10,1,138);[void]$manual.AddRow(10,2,140);$manual.CellsSRC(10,2,0).FormulaU='2 in';$manual.CellsSRC(10,2,1).FormulaU='0.5 in';$manual.CellsSRC(10,2,2).FormulaU='0.25 in'
    [void]$manual.AddRow(10,3,165);$manual.CellsSRC(10,3,0).FormulaU='1.5 in';$manual.CellsSRC(10,3,1).FormulaU='0.75 in';$manual.CellsSRC(10,3,2).FormulaU='0';$manual.CellsSRC(10,3,3).FormulaU='0';$manual.CellsSRC(10,3,4).FormulaU='4';$manual.CellsSRC(10,3,5).FormulaU='3'
    foreach($k in 4,5,6){[void]$manual.AddRow(10,$k,166);$manual.CellsSRC(10,$k,0).FormulaU="$((7-$k)*0.4) in";$manual.CellsSRC(10,$k,1).FormulaU="$($k*0.1) in";$manual.CellsSRC(10,$k,2).FormulaU="$($k-3)"}
    [void]$manual.AddSection(11);[void]$manual.AddRow(11,0,137);[void]$manual.AddRow(11,1,141);$manual.CellsSRC(11,1,0).FormulaU='0 in';$manual.CellsSRC(11,1,1).FormulaU='0.5 in';$manual.CellsSRC(11,1,2).FormulaU='1 in';$manual.CellsSRC(11,1,3).FormulaU='0.5 in'
    # picture, field, tabs
    $picture=$page.Import($png);$picture.NameU='Picture';$picture.CellsU('PinX').FormulaU='2 in';$picture.CellsU('PinY').FormulaU='1 in'
    $field=$page.DrawRectangle(3,0.5,4.5,1);$field.NameU='Field';$field.Text='Width: ';$c=$field.Characters;$c.Begin=7;$c.End=7;$c.AddCustomFieldU('Width',0)
    # layers
    $a=$page.Layers.Add('Layer A');$b=$page.Layers.Add('Layer B');$b.CellsC(4).FormulaU='0';$b.CellsC(5).FormulaU='0';$b.CellsC(2).FormulaU='4'
    $a.Add($box,0);$b.Add($box,0);$b.Add($styled,0)
    # group of two rectangles, guide
    $g1=$page.DrawRectangle(5,0.5,6,1.5);$g1.Text='Child one';$g2=$page.DrawRectangle(6.5,0.5,7.5,1.5)
    $w=$app.ActiveWindow;$sel=$page.CreateSelection(0);$sel.Select($g1,2);$sel.Select($g2,2);$group=$sel.Group();$group.NameU='Group'
    [void]$page.AddGuide(2,2,0)
    # master with text and fill, two instances: one untouched, one overridden
    $p2=$doc.Pages.Add();$p2.NameU='Masters';$seed=$p2.DrawRectangle(1,1,3,2);$seed.Text='Master text';$seed.CellsU('FillForegnd').FormulaU='RGB(255,200,0)';$seed.CellsU('LineWeight').FormulaU='4 pt'
    $master=$doc.Masters.Add();$master.NameU='Owned master';$inner=$master.Open();[void]$inner.Drop($seed,1,0.5);$inner.Close();$seed.Delete()
    $i1=$p2.Drop($master,2,8);$i1.NameU='Inherited';$i2=$p2.Drop($master,5,8);$i2.NameU='Overridden';$i2.Text='Local text';$i2.CellsU('FillForegnd').FormulaU='RGB(0,255,0)';$i2.CellsU('Width').FormulaU='3 in'
    # glued connector
    [void]$i1.AutoConnect($i2,0)
    $doc.Title='Owned rich legacy Visio fixture';$doc.Creator='Fixture Author';$doc.Company='Fixture Organization'
    $doc.Version=0xB0000;[void]$doc.SaveAsEx($save,0)
}catch{throw "line $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim()) => $($_.Exception.Message)"
}finally{
    if($doc){$doc.Saved=$true;$doc.Close()}
    [uint32]$owner=0;[void][RichOwned]::GetWindowThreadProcessId([IntPtr]$app.WindowHandle32,[ref]$owner);$app.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app);Remove-Item $png
    $left=Get-Process -Id $owner -ErrorAction SilentlyContinue;if($left -and $left.Name -eq 'VISIO' -and -not $left.WaitForExit(10000)){Stop-Process -Id $owner}
}
