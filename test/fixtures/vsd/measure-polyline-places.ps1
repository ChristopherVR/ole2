# Asks an own invisible Visio for places along the polylines of polyline-places.json. Each case has `p`, the points of
# a polyline in inches; `pre` and `post`, the ends of a line before and after it; `t`, shares of the length; and gets
# `at`, the places that POINTALONGPATH gives for them.
param([Parameter(Mandatory)][string]$InputPath,[Parameter(Mandatory)][string]$OutputPath)
$ErrorActionPreference='Stop';$inv=[Globalization.CultureInfo]::InvariantCulture
function Format-Inch($value){"$(([double]$value).ToString('R',$inv)) in"}
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
try{
  $app.AlertResponse=7;$doc=$app.Documents.Add('');$page=$doc.Pages.Item(1)
  $rows=foreach($case in Get-Content -Raw $InputPath|ConvertFrom-Json){
    $s=$page.DrawRectangle(0,0,1,1);while($s.RowCount(10) -gt 2){[void]$s.DeleteRow(10,2)}
    function Add-Row($type,$point){$r=$s.AddRow(10,-2,$type);$s.CellsSRC(10,$r,0).FormulaU=Format-Inch $point[0];$s.CellsSRC(10,$r,1).FormulaU=Format-Inch $point[1];$r}
    $s.CellsU('Geometry1.X1').FormulaU=Format-Inch $case.p[0][0];$s.CellsU('Geometry1.Y1').FormulaU=Format-Inch $case.p[0][1];$s.CellsU('Geometry1.NoFill').FormulaU='TRUE'
    if($case.pre){[void](Add-Row 139 $case.pre)}
    $r=Add-Row 193 $case.p[-1];$corners=$case.p[1..($case.p.Count-2)]|ForEach-Object{$_[0].ToString($inv),$_[1].ToString($inv)}
    $s.CellsSRC(10,$r,2).FormulaU="POLYLINE(1,1,$($corners -join ','))"
    if($case.post){[void](Add-Row 139 $case.post)}
    [void]$s.AddNamedRow(242,'V',0);$cell=$s.CellsU('User.V')
    $at=foreach($t in $case.t){$place=foreach($name in 'PNTX','PNTY'){$cell.FormulaU="$name(POINTALONGPATH(Geometry1.Path,$($t.ToString($inv))))";[Math]::Round($cell.ResultIU,6)};,@($place)}
    $s.Delete();$case|Add-Member -Force at @($at);$case|ConvertTo-Json -Compress -Depth 5
  }
  [IO.File]::WriteAllText([IO.Path]::GetFullPath($OutputPath),"[`n$($rows -join ",`n")`n]`n")
}finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
