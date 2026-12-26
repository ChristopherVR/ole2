# Opens each listed drawing in one new invisible Visio and writes what upgraded drawings carry: pictures, objects,
# links, texts, connection points, print setup and windows. -Reopen saves a copy and lists that one as well.
param([Parameter(Mandatory)][string]$ListPath,[Parameter(Mandatory)][string]$OutDir,[string]$ProofPath,[switch]$Reopen,[switch]$Brief,[switch]$Workspace)
$ErrorActionPreference='Stop'
Add-Type -TypeDefinition 'using System;using System.Runtime.InteropServices;public static class OwnU{[DllImport("user32.dll")]public static extern uint GetWindowThreadProcessId(IntPtr h,out uint p);}'
function Cell($s,$n){if($s.CellExistsU($n,0)){$x=$s.CellsU($n);"$($x.FormulaU)|$($x.ResultIU)"}else{'-'}}
function Shp($s){
  $o=[ordered]@{id=$s.ID;name=[string]$s.NameU;type=$s.Type;foreign=$s.ForeignType;size="$(Cell $s 'Width') $(Cell $s 'Height')"}
  if($s.Type -eq 4){foreach($n in 'ImgOffsetX','ImgOffsetY','ImgWidth','ImgHeight'){$o[$n]=Cell $s $n};$o.prog=try{[string]$s.ProgID}catch{'none'}
    $o.data=try{$b=$s.ForeignData;$h=[Security.Cryptography.SHA256]::HashData([byte[]]$b);"$($b.Length) $([Convert]::ToHexString($h).Substring(0,16))"}catch{'none'}}
  $o.data1=[string]$s.Data1;$o.data2=[string]$s.Data2;$o.data3=[string]$s.Data3
  $l=@();foreach($h in $s.Hyperlinks){$l+="$($h.NameU)|$($h.Description)|$($h.Address)|$($h.SubAddress)|$($h.ExtraInfo)|$($h.Frame)|$($h.NewWindow)|$($h.IsDefaultLink)"};$o.links=$l
  $c=@();if($s.SectionExists(7,0)){for($r=0;$r -lt $s.RowCount(7);$r++){$x=$s.CellsSRC(7,$r,0);$c+="$($x.RowNameU)|$($s.RowType(7,$r))|$($x.FormulaU)|$($s.CellsSRC(7,$r,1).FormulaU)"}};$o.points=$c
  $k=@();if($s.SectionExists(9,0)){for($r=0;$r -lt $s.RowCount(9);$r++){$x=$s.CellsSRC(9,$r,0);$k+="$($x.RowNameU)|$($s.RowType(9,$r))|$($x.FormulaU)|$($s.CellsSRC(9,$r,1).FormulaU)"}};$o.controls=$k
  $g=@();for($i=10;$i -lt 14;$i++){if($s.SectionExists($i,0)){for($r=1;$r -lt $s.RowCount($i);$r++){$g+="$($s.CellsSRC($i,$r,0).FormulaU)|$($s.CellsSRC($i,$r,1).FormulaU)"}}};$o.path=$g
  $kids=@();if($s.Type -eq 2){foreach($x in $s.Shapes){$kids+=Shp $x}};$o.children=$kids;$o
}
function Snap($doc){
  $pages=@();foreach($p in $doc.Pages){$q=[ordered]@{};foreach($n in 'PageLeftMargin','PageRightMargin','PageTopMargin','PageBottomMargin','ScaleX','ScaleY','PagesX','PagesY','CenterX','CenterY','OnPage','PrintGrid','PrintPageOrientation','PaperKind','PaperSource'){$q[$n]=Cell $p.PageSheet $n}
    $pages+=[ordered]@{name=[string]$p.NameU;print=$q;shapes=@($p.Shapes|ForEach-Object{Shp $_})}}
  $masters=@();foreach($m in $doc.Masters){$masters+=[ordered]@{name=[string]$m.NameU;shapes=@($m.Shapes|ForEach-Object{Shp $_})}}
  $w=@();foreach($x in $doc.Application.Windows){$w+="$($x.Type) $($x.SubType) zoom $([Math]::Round($x.Zoom,4))"};$w+=@($doc.Application.Documents|Where-Object{$_ -ne $doc}|ForEach-Object{"open $($_.Name)"})
  $e=@();foreach($x in $doc.EventList){$e+="$($x.Event)|$($x.Action)|$($x.Target)|$($x.TargetArgs)|$($x.Persistent)"}
  [ordered]@{printer=[string]$doc.Printer;margins="$($doc.LeftMargin('in')) $($doc.RightMargin('in')) $($doc.TopMargin('in')) $($doc.BottomMargin('in'))";scale="$($doc.PrintScale) $($doc.PrintFitOnPages) $($doc.PrintPagesAcross) $($doc.PrintPagesDown) $($doc.PrintLandscape) $($doc.PaperSize) $($doc.PrintCenteredH) $($doc.PrintCenteredV)"
    storage=[string]$doc.VBProjectData.Length;solutions=$doc.SolutionXMLElementCount;events=$e;windows=$w;pages=$pages;masters=$masters}
}
$app=New-Object -ComObject Visio.InvisibleApp
try{
  $app.Visible=$false;$app.EventsEnabled=$false;$app.AlertResponse=7
  [uint32]$q=0;[void][OwnU]::GetWindowThreadProcessId([IntPtr]$app.WindowHandle32,[ref]$q)
  $p=Get-Process -Id $q;@{processId=$p.Id;startTicks=$p.StartTime.ToUniversalTime().Ticks;executable=$p.Path}|ConvertTo-Json|Set-Content $ProofPath
  foreach($f in Get-Content $ListPath){
    $name=[IO.Path]::GetFileNameWithoutExtension($f);$doc=$null
    # Read only, not listed, hidden and without macros; stencils beside the drawing stay closed unless asked for.
    $flags=if($Workspace){138}else{458}
    try{
      $doc=$app.Documents.OpenEx($f,$flags);Snap $doc|ConvertTo-Json -Depth 60|Set-Content "$OutDir/$name.json";$msg="$name OK"
      if($Reopen){$r="$OutDir/$name-resaved.vsd";if(Test-Path $r){Remove-Item $r};$doc.Version=0xB0000;$doc.SaveAsEx($r,$(if($Workspace){2}else{0}));$doc.Saved=$true;$doc.Close();$doc=$null
        $doc=$app.Documents.OpenEx($r,$flags);Snap $doc|ConvertTo-Json -Depth 60|Set-Content "$OutDir/$name-resaved.json";$msg+=" reopen-same=$((Get-Content -Raw "$OutDir/$name.json") -ceq (Get-Content -Raw "$OutDir/$name-resaved.json"))"}
      $msg
    }catch{"$name FAIL $($_.Exception.Message) $($_.Exception.HResult) L$($_.InvocationInfo.ScriptLineNumber)"}
    finally{if($doc){$doc.Saved=$true;$doc.Close()}}
  }
}finally{$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
