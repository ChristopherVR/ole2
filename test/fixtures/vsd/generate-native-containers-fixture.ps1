# Regenerates native-containers.vsd with a new invisible Visio: a page for each container, whose user
# cells hold the box that Visio gave it when it fitted the container to its members (Fit) or made room
# for the shape named Extra (Grown). The container is then put back. Synthetic content only.
param([Parameter(Mandatory)][string]$SavePath)
$ErrorActionPreference='Stop'
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
function Add-User($s,$name,$formula){if(-not $s.SectionExists(242,1)){[void]$s.AddSection(242)};[void]$s.AddNamedRow(242,$name,0);$s.CellsU("User.$name").FormulaU=$formula}
function Join-Shapes($list){$q=$page.CreateSelection(0,0,$null);foreach($x in $list){$q.Select($x,2)};$q.Group()}
function Save-Box($name){
  $n=[Globalization.CultureInfo]::InvariantCulture;$i=0
  foreach($cell in 'PinX','PinY','Width','Height'){Add-User $page.PageSheet "$name$cell" ($box.CellsU($cell).ResultIU.ToString('R',$n)+' in')}
  foreach($cell in 'Width','Height','PinX','PinY'){$box.CellsU($cell).FormulaForceU=$old[$cell]}
}
try{$app.Visible=$false;$app.AlertResponse=7;$doc=$app.Documents.Add('');$number=0
foreach($case in 'plain','turned','oval','line','group','quarter','flipped','wide','Bottom','Bottom out','Top','Left','Right','Right middle','Bottom turned','Loose'){
  $number++;$page=if($number -eq 1){$doc.Pages.Item(1)}else{$doc.Pages.Add()};$page.Name=$case
  $margin=if($case -eq 'wide'){'0.5 in'}else{'0.125 in'}
  $members=@($page.DrawRectangle(3,3,4,4));$b=$page.DrawRectangle(5,4,6,4.5)
  switch($case){
    'turned'{$b.CellsU('Angle').FormulaU='30 deg'}
    'oval'{$b.Delete();$b=$page.DrawOval(5,3,7,4);$b.CellsU('Angle').FormulaU='25 deg'}
    'line'{$b.Delete();$b=$page.DrawLine(3.2,2.8,6.3,3)}
    {$_ -in 'group','quarter','flipped'}{
      $b.Delete();$b=Join-Shapes @($page.DrawRectangle(5,3,6,4),$page.DrawOval(6,4,7.5,5));$b.CellsU('Angle').FormulaU=@{group='30 deg';quarter='90 deg';flipped='-70 deg'}[$case]
      if($case -ne 'group'){$b.Shapes.Item(1).CellsU('PinX').FormulaU='-0.4 in'};if($case -eq 'flipped'){$b.CellsU('FlipY').FormulaU='TRUE'}}
  }
  $members+=$b;$box=$page.DrawRectangle(2.5,2.5,6.5,5)
  if($case -match '^(Bottom|Top|Left|Right|Loose)'){
    $edge=$Matches[1];$h=switch($edge){'Top'{$page.DrawRectangle(2.5,2.5,6.5,2.8)}'Right'{$page.DrawRectangle(2.5,2.5,2.8,5)}'Left'{$page.DrawRectangle(6.2,2.5,6.5,5)}default{$page.DrawRectangle(2.5,4.7,6.5,5)}}
    $h.Text='Heading';$box=Join-Shapes @($box,$h);$h=$box.Shapes.Item(2);Add-User $h 'msvStructureType' '"Heading"'
    if($edge -ne 'Loose'){Add-User $h 'msvSDContainerHeadingEdge' "`"$edge`""}
    $far=if($case -match 'out$'){-0.15}elseif($case -match 'middle$'){0}else{0.15}
    if($edge -in 'Left','Right'){$h.CellsU('Width').FormulaU='GUARD(0.3 in)';$h.CellsU('PinX').FormulaU=if($edge -eq 'Left'){"GUARD(Sheet.$($box.ID)!Width-$far in)"}else{"GUARD($far in)"}}
    else{$h.CellsU('Height').FormulaU='GUARD(0.3 in)';$h.CellsU('PinY').FormulaU=if($edge -eq 'Top'){"GUARD($far in)"}else{"GUARD(Sheet.$($box.ID)!Height-$far in)"}}
    if($case -match 'turned$'){$h.CellsU('Angle').FormulaU='10 deg'}
  }
  $box.NameU='Container';Add-User $box 'msvStructureType' '"Container"';Add-User $box 'msvSDContainerMargin' $margin;Add-User $box 'msvSDContainerResize' '0'
  $box.SendToBack();foreach($m in $members){$box.ContainerProperties.AddMember($m,2)}
  $old=@{};foreach($cell in 'Width','Height','PinX','PinY'){$old[$cell]=$box.CellsU($cell).FormulaU}
  $box.ContainerProperties.FitToContents();Save-Box 'Fit'
  $extra=$page.DrawOval(6,3,7.2,5.5);$extra.NameU='Extra'
  $box.ContainerProperties.AddMember($extra,1);Save-Box 'Grown';$box.ContainerProperties.RemoveMember($extra)
}
$doc.Title='Owned container fixture';$doc.Creator='Fixture Author';$doc.Company='Fixture Organization'
$doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($SavePath),0)
}catch{"line $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim()) => $($_.Exception.Message)"}
finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
