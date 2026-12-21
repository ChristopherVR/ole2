# Regenerates native-formulas.vsd with a new invisible Visio: cells that depend on each other within
# and across shapes, a style with three bases, and character, paragraph, line, fill and text block
# cells set to distinct values. Synthetic content only; bytes differ between runs.
param([Parameter(Mandatory)][string]$SavePath)
$ErrorActionPreference='Stop'
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
try{$app.Visible=$false;$app.EventsEnabled=$false;$app.AlertResponse=7
$doc=$app.Documents.Add('');$page=$doc.Pages.Item(1)
$s=$page.DrawRectangle(1,1,4,3);$s.NameU='Cells'
$n=$s.AddRow(7,-2,153);$s.CellsSRC(7,0,0).FormulaU='Width*0.5';$s.CellsSRC(7,0,1).FormulaU='Height*1'
$n=$s.AddRow(7,-2,153);$s.CellsSRC(7,1,0).FormulaU='1 in';$s.CellsSRC(7,1,1).FormulaU='0.5 in'
$n=$s.AddNamedRow(242,'Ratio',0);$s.CellsU('User.Ratio').FormulaU='Width/Height'
$n=$s.AddNamedRow(242,'Plain',0);$s.CellsU('User.Plain').FormulaU='42'
$n=$s.AddNamedRow(243,'Cost',0);$s.CellsU('Prop.Cost.Label').FormulaU='"Cost"';$s.CellsU('Prop.Cost').FormulaU='Height*2'
$n=$s.AddNamedRow(9,'Ctl',0);$s.CellsU('Controls.Ctl').FormulaU='Width*0.25';$s.CellsU('Controls.Ctl.Y').FormulaU='Height*0.75'
$n=$s.AddNamedRow(240,'Act',0);$s.CellsU('Actions.Act.Menu').FormulaU='"Do it"'
$h=$s.AddHyperlink();$h.Description='Example';$h.Address='https://example.invalid/'
$n=$s.AddSection(6);$n=$s.AddRow(6,-2,0);$s.CellsSRC(6,0,0).FormulaU='Width+Height'
$s.CellsU('LockWidth').FormulaU='1'
$s.CellsU('Rounding').FormulaU='Height*0.1'
$s.CellsU('TxtWidth').FormulaU='Width*0.8';$s.CellsU('TxtPinX').FormulaU='Width*0.5'
$s.Text='abc';$s.CellsSRC(3,0,7).FormulaU='Height*0.1';$s.CellsSRC(4,0,0).FormulaU='Width*0.05';$s.CellsU('LeftMargin').FormulaU='Width*0.01'
$s.CellsU('ShdwOffsetX').FormulaU='Width*0.02'
$l=$page.DrawLine(5,5,7,6);$l.NameU='Line'
$t=$page.DrawRectangle(5,1,6,2);$t.CellsU('PinX').FormulaU='Cells!PinX+3 in';$t.CellsU('Width').FormulaU='-Cells!Height+4 in';$t.CellsU('Height').FormulaU='IF(Width>1 in,2 in,MAX(1 in,Width/3))';$t.CellsU('Angle').FormulaU='(Width-Height)*10 deg/1 in'
$st=$doc.Styles.Add('Mixed bases','Normal',$true,$true,$true);$st.LineBasedOn='Guide';$st.FillBasedOn='None';$st.TextBasedOn='Text Only'
$f=$page.DrawRectangle(1,8,4,10);$f.NameU='Formats';$f.Text="One two three`nBullet`nLast";$f.LineStyle='Guide';$f.FillStyle='None';$f.TextStyle='Text Only'
$m=$page.DrawRectangle(5,8,7,10);$m.NameU='Mixed';$m.Text='Mixed';$m.Style='Mixed bases'
foreach($e in @(@('BeginArrow','4'),@('EndArrow','5'),@('BeginArrowSize','1'),@('EndArrowSize','4'),@('LineCap','2'),@('Rounding','0.2 in'),@('ShdwForegnd','3'),@('ShdwBkgnd','4'),@('ShdwPattern','2'),@('ShdwForegndTrans','25%'),@('FillBkgndTrans','75%'),@('FillBkgnd','5'),@('LineColorTrans','40%'),@('TextBkgnd','4'),@('VerticalAlign','2'),@('RightMargin','0.3 in'),@('TopMargin','0.4 in'),@('BottomMargin','0.5 in'),@('DefaultTabstop','0.75 in'),@('TextDirection','1'),@('ShdwOffsetX','0.1 in'))){$f.CellsU($e[0]).FormulaU=$e[1]}
$c=$f.Characters;$c.Begin=0;$c.End=3;$c.CharProps(0)=$doc.Fonts.Item('Arial').ID;$c.CharProps(1)=3;$c.CharProps(2)=1;$c.CharProps(3)=1;$c.CharProps(4)=1;$c.CharProps(7)=20
$c=$f.Characters;$c.Begin=4;$c.End=7;$c.CharProps(2)=12;$c.CharProps(3)=2;$c.CharProps(4)=2
$c=$f.Characters;$c.Begin=14;$c.End=20;$c.ParaProps(6)=1;$c.ParaProps(7)=3;$c.ParaProps(0)=0.1;$c.ParaProps(1)=0.2
$f.CellsSRC(3,0,8).FormulaU='TRUE';$f.CellsSRC(3,1,10).FormulaU='TRUE';$f.CellsSRC(3,0,5).FormulaU='80%'
foreach($e in @(@(1,'0.21 in'),@(2,'0.31 in'),@(3,'-150%'),@(4,'6 pt'),@(5,'9 pt'))){$f.CellsSRC(4,1,$e[0]).FormulaU=$e[1]}
$page.NameU='First sheet';$p2=$doc.Pages.Add();$p2.NameU='Second sheet';$p2.Background=1;$n=$p2.DrawRectangle(1,1,2,2)
$doc.Title='Owned cell reference fixture';$doc.Creator='Fixture Author';$doc.Company='Fixture Organization'
$doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($SavePath),0)
"fonts: "+(($doc.Fonts|Select-Object -First 8|ForEach-Object {"$($_.ID)=$($_.Name)"}) -join ', ')
}catch{"line $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim()) => $($_.Exception.Message)"}
finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
