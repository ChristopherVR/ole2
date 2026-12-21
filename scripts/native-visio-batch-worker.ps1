# Opens each listed drawing in one new invisible Visio, dumps a JSON snapshot; optional save+reopen.
param([Parameter(Mandatory)][string]$ListPath,[Parameter(Mandatory)][string]$OutDir,[string]$ProofPath,[switch]$Reopen,[switch]$Brief)
$ErrorActionPreference='Stop'
Add-Type -TypeDefinition 'using System;using System.Runtime.InteropServices;public static class OwnW{[DllImport("user32.dll")]public static extern uint GetWindowThreadProcessId(IntPtr h,out uint p);}'
function Sec($s,$section,$cols){
  $rows=@();if(-not $s.SectionExists($section,0)){return ,$rows}
  for($r=0;$r -lt $s.RowCount($section);$r++){$v=@();for($c=0;$c -lt $cols;$c++){if($s.CellsSRCExists($section,$r,$c,0)){$x=$s.CellsSRC($section,$r,$c);$v+="$c|$($x.FormulaU)|$($x.ResultIU)"}};$rows+=,@("t$($s.RowType($section,$r))")+$v}
  return ,$rows
}
$names='PinX','PinY','Width','Height','LocPinX','LocPinY','Angle','FlipX','FlipY','TxtPinX','TxtPinY','TxtWidth','TxtHeight','TxtLocPinX','TxtLocPinY','TxtAngle','LineColor','LinePattern','LineWeight','LineCap','Rounding','BeginArrow','EndArrow','BeginArrowSize','EndArrowSize','FillForegnd','FillBkgnd','FillPattern','FillForegndTrans','FillBkgndTrans','ShdwForegnd','ShdwPattern','LeftMargin','RightMargin','TopMargin','BottomMargin','VerticalAlign','TextBkgnd','LayerMember','BeginX','BeginY','EndX','EndY','LineColorTrans'
function Shp($s,$d){
  $c=[ordered]@{};if(-not $Brief){foreach($n in $names){if($s.CellExistsU($n,0)){$x=$s.CellsU($n);$c[$n]="$($x.FormulaU)|$($x.ResultIU)"}}}
  $o=[ordered]@{id=$s.ID;name=[string]$s.NameU;type=$s.Type;text=[string]$s.Characters.Text;cells=$c}
  if(-not $Brief){
   $o.line=[string]$s.LineStyle;$o.fill=[string]$s.FillStyle;$o.txt=[string]$s.TextStyle
   $o.master=if($null -eq $s.Master){$null}else{$s.Master.ID}
   $o.chars=Sec $s 3 20;$o.paras=Sec $s 4 16;$o.tabs=Sec $s 5 10
   # Characters runs: begin/end
   # formatting row of each character
   $ch=$s.Characters;$n=[Math]::Min(120,$ch.CharCount);$cr='';$pr='';for($i=0;$i -lt $n;$i++){$ch.Begin=$i;$ch.End=$i+1;$cr+="$($ch.CharPropsRow(0))";$pr+="$($ch.ParaPropsRow(0))"};$o.charRuns=$cr;$o.paraRuns=$pr
   $g=@();for($k=10;$k -lt 40;$k++){if($s.SectionExists($k,0)){$g+=,@{section=$k;rows=(Sec $s $k 8)}}};$o.geom=$g
  }
  $kids=@();if($s.Type -eq 2 -and $d -lt 32){foreach($x in $s.Shapes){$kids+=Shp $x ($d+1)}};$o.children=$kids
  return $o
}
function Snap($doc){
  $pages=@();foreach($p in $doc.Pages){$sh=@();foreach($s in $p.Shapes){$sh+=Shp $s 0};$ly=@();foreach($l in $p.Layers){$cl=@();for($c=0;$c -lt 9;$c++){$cl+=[string]$l.CellsC($c).FormulaU};$ly+=[ordered]@{name=[string]$l.NameU;cells=$cl}};$pages+=[ordered]@{id=$p.ID;name=[string]$p.NameU;layers=$ly;shapes=$sh;connects=$p.Connects.Count}}
  $ms=@();foreach($m in $doc.Masters){$sh=@();foreach($s in $m.Shapes){$sh+=Shp $s 0};$ms+=[ordered]@{id=$m.ID;name=[string]$m.NameU;shapes=$sh}}
  $st=@();if(-not $Brief){foreach($x in $doc.Styles){$cc=[ordered]@{};foreach($n in 'LineColor','LinePattern','LineWeight','FillForegnd','FillPattern','Char.Size','Char.Font','Char.Color','Char.Style','Para.HorzAlign'){if($x.CellExistsU($n,0)){$q=$x.CellsU($n);$cc[$n]="$($q.FormulaU)|$($q.ResultIU)"}};$st+=[ordered]@{id=$x.ID;name=[string]$x.NameU;basedOn=[string]$x.BasedOn;line=[string]$x.LineBasedOn;cells=$cc}}}
  return [ordered]@{pages=$pages;masters=$ms;styles=$st}
}
$app=New-Object -ComObject Visio.InvisibleApp
try{
  $app.Visible=$false;$app.EventsEnabled=$false;$app.AlertResponse=7
  [uint32]$q=0;[void][OwnW]::GetWindowThreadProcessId([IntPtr]$app.WindowHandle32,[ref]$q)
  $p=Get-Process -Id $q;@{processId=$p.Id;startTicks=$p.StartTime.ToUniversalTime().Ticks;executable=$p.Path}|ConvertTo-Json|Set-Content $ProofPath
  foreach($f in Get-Content $ListPath){
    $name=[IO.Path]::GetFileNameWithoutExtension($f);$doc=$null
    try{
      $doc=$app.Documents.OpenEx($f,458);$snap=Snap $doc;$snap|ConvertTo-Json -Depth 60 -Compress|Set-Content "$OutDir/$name.json"
      $msg="$name OK pages=$($doc.Pages.Count) text1=$(($doc.Pages.Item(1).Shapes|Select-Object -First 1).Text -replace "`n",'\n')"
      if($Reopen){$r="$OutDir/$name-resaved.vsd";if(Test-Path $r){Remove-Item $r};$doc.Version=0xB0000;$doc.SaveAsEx($r,0);$doc.Saved=$true;$doc.Close();$doc=$null
        $doc=$app.Documents.OpenEx($r,458);$s2=Snap $doc;$s2|ConvertTo-Json -Depth 60 -Compress|Set-Content "$OutDir/$name-resaved.json";$msg+=" reopen-same=$((Get-Content -Raw "$OutDir/$name.json") -ceq (Get-Content -Raw "$OutDir/$name-resaved.json"))"}
      $msg
    }catch{"$name FAIL $($_.Exception.Message) $($_.Exception.HResult) L$($_.InvocationInfo.ScriptLineNumber)"}
    finally{if($doc){$doc.Saved=$true;$doc.Close()}}
  }
}finally{$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
