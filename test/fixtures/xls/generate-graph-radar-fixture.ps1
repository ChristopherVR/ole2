# Makes workbook-graph-radar.xls from the charts in workbook-graph-radar.expected.json and writes down where Microsoft Graph puts them.
param([string]$Folder=$PSScriptRoot)
$ErrorActionPreference='Stop'
$json=Join-Path $Folder 'workbook-graph-radar.expected.json'
$cases=Get-Content $json -Raw|ConvertFrom-Json
$out=[Collections.Generic.List[string]]::new()
$excel=New-Object -ComObject Excel.Application
try{
 $excel.Visible=$false;$excel.DisplayAlerts=$false
 $book=$excel.Workbooks.Add();$sheet=$book.Worksheets.Item(1)
 foreach($q in $cases){
  $o=$sheet.OLEObjects().Add('MSGraph.Chart.8');$c=$o.Object;$g=$c.Application;$ds=$g.DataSheet
  [void]$ds.Cells.ClearContents()
  for($k=0;$k -lt $q.cats.Count;$k++){$ds.Cells.Item(1,$k+2).Value=$q.cats[$k]}
  for($n=0;$n -lt $q.names.Count;$n++){$ds.Cells.Item($n+2,1).Value=$q.names[$n];for($k=0;$k -lt $q.cats.Count;$k++){$ds.Cells.Item($n+2,$k+2).Value=[string]$q.data[$k][$n]}}
  for($n=$q.names.Count;$n -lt 3;$n++){$ds.Rows.Item($n+2).Include=$false}
  for($n=$q.cats.Count;$n -lt 4;$n++){$ds.Columns.Item($n+2).Include=$false}
  $c.ChartType=$q.type
  if($q.legend){$c.HasLegend=$true;$c.Legend.Position=$q.legend}else{$c.HasLegend=$false}
  if($q.title){$c.HasTitle=$true;$c.ChartTitle.Text=$q.title}
  $c.Width=$q.ask[0]/0.7125;$c.Height=$q.ask[1]/0.7125
  $p=$c.PlotArea;$q.plot=@($p.InsideLeft,$p.InsideTop,$p.InsideWidth,$p.InsideHeight|ForEach-Object{[math]::Round([double]$_,2)})
  $g.Update();$g.Quit();$q.size=@($o.Width,$o.Height)
  $out.Add(($q|ConvertTo-Json -Compress -Depth 5))
 }
 $book.RemovePersonalInformation=$true
 $book.SaveAs((Join-Path $Folder 'workbook-graph-radar.xls'),56);$book.Close($false)
 [IO.File]::WriteAllText($json,"[`n"+($out -join ",`n")+"`n]`n")
}finally{$excel.Quit()}
