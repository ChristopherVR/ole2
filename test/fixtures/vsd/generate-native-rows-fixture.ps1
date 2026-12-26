# Two masters: a shape with every kind of rows that have names, and a container with a heading in four styles, made
# for this file. Before and after Visio changes the rows of the first master. Runs in an own invisible Visio.
param([Parameter(Mandatory)][string]$BeforePath,[Parameter(Mandatory)][string]$AfterPath)
$ErrorActionPreference='Stop'
$app=New-Object -ComObject Visio.InvisibleApp;$doc=$null
function Row($shape,$section,$name,$cell,$formula){[void]$shape.AddNamedRow($section,$name,0);$shape.CellsU($cell).FormulaU=$formula}
try{
  $app.AlertResponse=7;$doc=$app.Documents.Add('')
  $doc.Title='Owned named rows fixture';$doc.Creator='Fixture Author';$doc.Company='Fixture Organization'
  $page=$doc.Pages.Item(1);$page.Name='Rows'
  $rows=$doc.Masters.Add();$rows.Name='Rows';$s=$rows.DrawRectangle(1,1,3,2)
  Row $s 242 'Alpha' 'User.Alpha' '7';Row $s 242 'Beta' 'User.Beta' 'Width*2';Row $s 243 'Cost' 'Prop.Cost' '"x"';Row $s 240 'Act' 'Actions.Act.Action' 'NA()'
  [void]$s.AddRow(7,0,153);$s.CellsU('Connections.X1').FormulaU='Width*0.5';$s.CellsSRC(7,0,0).RowNameU='North'
  [void]$s.AddRow(9,0,0);$s.CellsU('Controls.Row_1.X').FormulaU='Width*0.25'
  $link=$s.AddHyperlink();$link.Name='Go';$link.Address='x.htm'
  [void]$page.Drop($rows,4,4);$wide=$page.Drop($rows,4,7);$wide.CellsU('Width').FormulaU='3 in';$own=$page.Drop($rows,4,9);Row $own 242 'Own' 'User.Own' '1'
  # A container: a group with a frame that has a heading at the top, at the bottom, or none.
  $box=$doc.Masters.Add();$box.Name='Box';[void]$box.DrawRectangle(0,0,3,2);[void]$box.DrawRectangle(0,1.75,3,2);$g=$box.CreateSelection(1).Group()
  $frame=$g.Shapes.Item(1);$head=$g.Shapes.Item(2);$head.Text='Heading';$name=$g.NameID
  Row $g 242 'msvStructureType' 'User.msvStructureType' '"Container"';Row $g 242 'msvSDContainerMargin' 'User.msvSDContainerMargin' '0.25 in'
  Row $g 242 'msvSDContainerResize' 'User.msvSDContainerResize' '0';Row $g 242 'msvSDHeadingStyle' 'User.msvSDHeadingStyle' '1';Row $g 242 'msvSDHeadingStyleCount' 'User.msvSDHeadingStyleCount' '2'
  Row $head 242 'msvStructureType' 'User.msvStructureType' '"Heading"'
  Row $head 242 'msvSDContainerHeadingEdge' 'User.msvSDContainerHeadingEdge' "INDEX($name!User.msvSDHeadingStyle-1,`"Bottom;Top`")"
  $head.CellsU('Width').FormulaU="$name!Width*1";$head.CellsU('Height').FormulaU="IF($name!User.msvSDHeadingStyle=0,0 in,0.25 in)"
  $head.CellsU('PinX').FormulaU="$name!Width*0.5";$head.CellsU('PinY').FormulaU="IF($name!User.msvSDHeadingStyle=2,Height*0.5,$name!Height-Height*0.5)"
  $head.CellsU('Geometry1.NoShow').FormulaU="$name!User.msvSDHeadingStyle=0";$head.CellsU('HideText').FormulaU="$name!User.msvSDHeadingStyle=0"
  [void]$g.AddSection(7);foreach($i in 0,1){[void]$g.AddRow(7,-2,153)};$g.CellsU('Connections.X1').FormulaU='Width*0.5';$g.CellsU('Connections.Y2').FormulaU='Height*0.5'
  foreach($style in 1,0,2){
    $p=$doc.Pages.Add();$p.Name="Heading $style";$a=$p.DrawRectangle(2,3,3,4);$b=$p.DrawRectangle(4,4.5,5.5,5.25);$sel=$p.CreateSelection(0);$sel.Select($a,2);$sel.Select($b,2)
    $c=$p.DropContainer($box,$sel);if($style -ne 1){$c.CellsU('User.msvSDHeadingStyle').FormulaU="$style"};$c.Shapes.Item(2).Text='Team';$c.ContainerProperties.FitToContents()
  }
  $empty=$doc.Pages.Add();$empty.Name='Free';[void]$empty.DrawRectangle(2,3,3,4);[void]$empty.DrawRectangle(4,4.5,5.5,5.25)
  $doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($BeforePath),0)
  $k=$rows.Open();$s=$k.Shapes.Item(1);Row $s 242 'Gamma' 'User.Gamma' '5';$s.DeleteRow(242,$s.CellsRowIndexU('User.Beta'));Row $s 243 'Extra' 'Prop.Extra' '"y"';$s.DeleteRow(240,0);$k.Close()
  $doc.Version=0xB0000;[void]$doc.SaveAsEx([IO.Path]::GetFullPath($AfterPath),0)
}finally{if($doc){$doc.Saved=$true;$doc.Close()};$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
