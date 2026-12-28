# How Visio 16 saves ShapeSheet formulas that give text or a colour, and rows added by hand
# (sheet-values-native.md). Without -CoreOutputPath: original.vsdx, native.vsdx with the edits of
# evidence.json made in Visio, and in evidence.json what every cell then holds. With it: opens a
# drawing that ooxml-core made from original.vsdx with the same edits, compares the cells, then
# changes the width of the shapes in Visio and compares again, so the formulas are alive.
param(
 [string]$OutputDirectory=(Join-Path $env:TEMP ('visio-sheet-values-'+[guid]::NewGuid().ToString('N'))),
 [string]$CoreOutputPath
)
$ErrorActionPreference='Stop'
$directory=[IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Force -Path $directory|Out-Null
$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
$sections=@{User=242;Property=243;Scratch=6;Actions=240;Hyperlink=244;Controls=9;Connections=7}
function Get-Sheet($where){if($where -eq 'document'){$document.DocumentSheet}elseif($where -eq 'page'){$document.Pages.Item(1).PageSheet}else{$document.Pages.Item(1).Shapes.ItemFromID([int]$where)}}
function Read-Cells($edits){
 # Every cell the edits name, and every cell that reads one: formula, result and error.
 $result=[ordered]@{}
 foreach($edit in $edits){foreach($name in @($edit.cells)){
  if(-not $name){continue}
  $sheet=Get-Sheet $edit.sheet;$key="$($edit.sheet)!$name"
  if(-not $sheet.CellExistsU($name,0)){$result[$key]='missing';continue}
  $cell=$sheet.CellsU($name);$result[$key]="$($cell.FormulaU)|$($cell.ResultStrU(''))|$($cell.Error)"
 }}
 $result
}
try {
 $app.AlertResponse=7;$app.EventsEnabled=0
 $evidencePath=Join-Path $directory 'evidence.json'
 if($CoreOutputPath){
  $evidence=Get-Content -Raw -LiteralPath $evidencePath|ConvertFrom-Json
  $document=$app.Documents.OpenEx([IO.Path]::GetFullPath($CoreOutputPath),202);$wrong=0;$count=0
  function Compare-Cells($expected){
   $actual=Read-Cells $evidence.edits
   foreach($item in $expected.PSObject.Properties){$script:count++;if([string]$actual[$item.Name] -cne $item.Value){$script:wrong++;Write-Output "DIFFERENT $($item.Name)`n  Visio $($item.Value)`n  ours  $($actual[$item.Name])"}}
  }
  Compare-Cells $evidence.after
  foreach($id in $evidence.shapes){(Get-Sheet $id).CellsU('Width').FormulaForceU='1.5 in'}
  Compare-Cells $evidence.narrow
  $document.Pages.Item(1).Export((Join-Path $directory 'core.png'))
  Write-Output "$($count-$wrong) of $count cells are as after the edits in Visio $($app.Version)."
  return
 }
 $document=$app.Documents.Add('');$document.Creator='';$document.Company='';$page=$document.Pages.Item(1)
 $page.PageSheet.CellsU('PageWidth').FormulaU='8 in';$page.PageSheet.CellsU('PageHeight').FormulaU='4 in'
 function Add-Box($x,$y){
  $shape=$page.DrawRectangle($x,$y,$x+3,$y+1)
  foreach($row in @('Note','"Done"'),@('Next','"-"'),@('Size','""'),@('Tint','0'),@('Same','0')){[void]$shape.AddNamedRow(242,$row[0],0);$shape.CellsU("User.$($row[0])").FormulaU=$row[1]}
  [void]$shape.AddNamedRow(243,'State',0);$shape.CellsU('Prop.State').FormulaU='"New"';$shape.CellsU('Prop.State.Label').FormulaU='"State"'
  $shape.CellsU('FillForegnd').FormulaU='RGB(255,255,255)';$shape.CellsU('LineColor').FormulaU='RGB(0,0,0)'
  $shape
 }
 $box=Add-Box 0.5 0.5;$master=$document.Masters.Drop($box,0,0);$master.Name='Card';$box.Delete()
 $plain=Add-Box 0.5 0.5;$instance=$page.Drop($master,6,1)
 [void]$page.PageSheet.AddNamedRow(242,'Rate',0);$page.PageSheet.CellsU('User.Rate').FormulaU='2'
 [void]$document.DocumentSheet.AddNamedRow(242,'Level',0);$document.DocumentSheet.CellsU('User.Level').FormulaU='3'
 $reader=$page.DrawRectangle(0.5,2.5,2,3.5);[void]$reader.AddNamedRow(242,'Level',0);$reader.CellsU('User.Level').FormulaU='TheDoc!User.Level*2'
 $document.SaveAs((Join-Path $directory 'original.vsdx'))|Out-Null
 $edits=@()
 function Add-Cell($sheet,$cell,$formula){$script:edits+=[ordered]@{sheet=$sheet;cell=$cell;formula=$formula;cells=@($cell)}}
 function Add-Row($sheet,$section,$name,$cells){$edit=[ordered]@{sheet=$sheet;section=$section;cells=$cells};if($name){$edit.name=$name};$script:edits+=$edit}
 foreach($shape in $plain,$instance){
  $id=[string]$shape.ID
  Add-Cell $id 'User.Next' 'User.Note&" soon"'
  Add-Cell $id 'User.Size' 'IF(Width>2 in,"big","small")'
  Add-Cell $id 'User.Tint' 'IF(Width>2 in,RGB(255,200,0),RGB(0,200,255))'
  Add-Cell $id 'User.Same' 'STRSAME(User.Note,"done",TRUE)'
  Add-Cell $id 'Prop.State' 'UPPER(User.Size)&": "&(10/3)'
  Add-Cell $id 'Prop.State.Label' '"Same "&User.Same'
  Add-Cell $id 'FillForegnd' 'User.Tint'
  Add-Cell $id 'LineColor' 'IF(User.Same,RGB(200,0,0),RGB(0,0,200))'
  Add-Cell $id 'EventDrop' 'SETF(GetRef(User.Note),7)'
  Add-Row $id 'User' $null @('User.Row_6','User.Row_6.Prompt')
  Add-Row $id 'User' 'Cost' @('User.Cost')
  Add-Row $id 'Property' 'Cost' @('Prop.Cost','Prop.Cost.Type')
  Add-Row $id 'Scratch' $null @('Scratch.X1','Scratch.D1')
  Add-Row $id 'Scratch' $null @('Scratch.A2')
  Add-Row $id 'Actions' 'Go' @('Actions.Go.Menu','Actions.Go.Checked')
  Add-Row $id 'Hyperlink' $null @('Hyperlink.Row_1.Address')
  Add-Row $id 'Controls' $null @('Controls.Row_1','Controls.Row_1.CanGlue')
  Add-Row $id 'Connections' $null @('Connections.X1','Connections.Y1')
  Add-Cell $id 'User.Cost' '4.5'
  Add-Cell $id 'Scratch.A2' 'User.Cost*2'
 }
 Add-Row 'page' 'User' 'Title' @('User.Title')
 Add-Cell 'page' 'User.Title' '"Rate "&User.Rate'
 Add-Row 'document' 'User' 'Title' @('User.Title')
 Add-Cell 'document' 'User.Title' '"Level "&User.Level'
 Add-Cell 'document' 'User.Level' '5'
 $edits+=[ordered]@{sheet=[string]$reader.ID;cells=@('User.Level')}
 foreach($edit in $edits){
  $sheet=Get-Sheet $edit.sheet
  if($edit.section){if($edit.name){[void]$sheet.AddNamedRow($sections[$edit.section],$edit.name,0)}else{[void]$sheet.AddRow($sections[$edit.section],-2,0)}}
  elseif($edit.formula){$sheet.CellsU($edit.cell).FormulaU=$edit.formula}
 }
 $document.SaveAs((Join-Path $directory 'native.vsdx'))|Out-Null
 $evidence=[ordered]@{visio=$app.Version;shapes=@([string]$plain.ID,[string]$instance.ID);edits=$edits;after=Read-Cells $edits}
 $page.Export((Join-Path $directory 'native.png'))
 foreach($id in $evidence.shapes){(Get-Sheet $id).CellsU('Width').FormulaForceU='1.5 in'}
 $evidence.narrow=Read-Cells $edits
 $document.SaveAs((Join-Path $directory 'narrow.vsdx'))|Out-Null
 $page.Export((Join-Path $directory 'narrow.png'))
 $evidence|ConvertTo-Json -Depth 6|Set-Content -LiteralPath $evidencePath -Encoding utf8
 Write-Output "$($edits.Count) edits recorded with Visio $($app.Version) in $directory."
} finally {
 if($document){$document.Saved=$true;$document.Close()}
 $app.Quit()
 [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
