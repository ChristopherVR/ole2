# Regenerates native-masters.vsd with a new invisible Visio: a master with a group of three shapes on two
# layers, one of them hidden, a master with a shape on both, instances that change some values, a shape
# that reads one of an instance, and two instances of a master with fields in its text, the second with
# one more field that Visio put in. Synthetic content only.
param([Parameter(Mandatory)][string]$SavePath)
$ErrorActionPreference='Stop'
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
try{$app.Visible=$false;$app.EventsEnabled=$false;$app.AlertResponse=7;$doc=$app.Documents.Add('');$page=$doc.Pages.Item(1);$page.Name='Instances'
$work=$doc.Pages.Add();$alpha=$work.Layers.Add('Alpha');$beta=$work.Layers.Add('Beta');[void]$work.Layers.Add('Unused');$beta.CellsC(4).FormulaU='0'
$a=$work.DrawRectangle(1,1,2,2);$b=$work.DrawOval(3,1,4,3);$b.Text='In';$b.CellsU('LineWeight').FormulaU='3 pt';$c=$work.DrawRectangle(5,1,6,2)
$alpha.Add($a,1);$beta.Add($b,1);$alpha.Add($c,1)
$q=$work.CreateSelection(0,0,$null);foreach($x in $a,$b,$c){$q.Select($x,2)};$group=$q.Group()
$wide=$work.DrawRectangle(1,4,3,5);$wide.Text='W is  and H is .';$t=$wide.Characters;$t.Begin=15;$t.End=15;$t.AddCustomFieldU('Height',8);$t=$wide.Characters;$t.Begin=5;$t.End=5;$t.AddCustomFieldU('Width*2',1)
$one=$work.DrawRectangle(6,1,7,2);$alpha.Add($one,1);$beta.Add($one,1)
$masters=@{};foreach($pair in @('Trio',$group),@('Layered',$one),@('Fielded',$wide)){$m=$doc.Masters.Add();$m.Name=$pair[0];$inner=$m.Open();[void]$inner.Drop($pair[1],1,1);$inner.Close();$masters[$pair[0]]=$m}
$work.Delete(0)
$first=$page.Drop($masters.Trio,3,5);$second=$page.Drop($masters.Trio,3,8);$second.CellsU('Width').FormulaU='3 in';$second.Shapes.Item(2).CellsU('FillForegnd').FormulaU='2';$second.Shapes.Item(2).Text='Own'
$reader=$page.DrawRectangle(6,6,7,7);$reader.NameU='Reader';$reader.CellsU('Width').FormulaU="Sheet.$($first.Shapes.Item(2).ID)!Width*2"
$plain=$page.Drop($masters.Fielded,3,1);$plain.NameU='Before';$plain.CellsU('Width').FormulaU='3 in';$done=$page.Drop($masters.Fielded,6,1);$done.NameU='After';$done.CellsU('Width').FormulaU='3 in'
$t=$done.Characters;$t.Begin=0;$t.End=0;$t.AddCustomFieldU('PinY',2)
$other=$doc.Pages.Add();$other.Name='Layers';[void]$other.Layers.Add('Zero');[void]$other.Layers.Add('BETA')
$doc.Title='Owned master fixture';$doc.Creator='Fixture Author';$doc.Company='Fixture Organization'
$doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($SavePath),0)
}catch{"line $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim()) => $($_.Exception.Message)"}
finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
