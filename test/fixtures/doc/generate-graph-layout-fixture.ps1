# Makes graph-layout.doc from the charts in graph-layout.expected.json and writes down where Microsoft Graph puts them.
param([string]$Folder=$PSScriptRoot)
$ErrorActionPreference='Stop'
$cases=Get-Content (Join-Path $Folder 'graph-layout.expected.json') -Raw|ConvertFrom-Json
$m=[Type]::Missing;$out=[Collections.Generic.List[string]]::new()
function Get-Box($o){,@($o.Left,$o.Top,$o.Width,$o.Height|ForEach-Object{[math]::Round([double]$_,2)})}
$word=New-Object -ComObject Word.Application
try{
 $word.Visible=$false;$word.DisplayAlerts=0
 $doc=$word.Documents.Add()
 foreach($q in $cases){
  $doc.Content.InsertParagraphAfter();$r=$doc.Paragraphs.Item($doc.Paragraphs.Count).Range;$r.Collapse(1)
  $c=$doc.InlineShapes.AddOLEObject('MSGraph.Chart.8',$m,$false,$false,$m,$m,$m,$r).OLEFormat.Object;$g=$c.Application;$ds=$g.DataSheet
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
  if($q.legend){$q.legendBox=Get-Box $c.Legend}
  $g.Update();$g.Quit()
  $s=$doc.InlineShapes.Item($doc.InlineShapes.Count);$q.size=@($s.Width,$s.Height)
  $out.Add(($q|ConvertTo-Json -Compress -Depth 5))
 }
 $doc.RemovePersonalInformation=$true
 $doc.SaveAs([ref](Join-Path $Folder 'graph-layout.doc'),[ref]0);$doc.Close($false)
 "[`n"+($out -join ",`n")+"`n]"|Set-Content (Join-Path $Folder 'graph-layout.expected.json')
}finally{$word.Quit($false)}
