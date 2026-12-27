param([string]$OutputDirectory = (Join-Path $env:TEMP ('visio-hidden-groups-' + [guid]::NewGuid().ToString('N'))))
# What the arrange commands do with a group its layers hide while a member shows. Owned native Visio oracle; no user
# instance is accessed. Each case is a fresh copy of one page.
$ErrorActionPreference='Stop'
$directory=[IO.Path]::GetFullPath($OutputDirectory)
if ((Test-Path -LiteralPath $directory) -and @(Get-ChildItem -LiteralPath $directory).Count) { throw 'Use a fresh output directory to avoid native overwrite dialogs.' }
if(-not (Test-Path -LiteralPath $directory)){New-Item -ItemType Directory -Path $directory | Out-Null}
if(Get-Process VISIO -ErrorAction SilentlyContinue) { throw 'Visio is running; it shares one instance.' }
$app=New-Object -ComObject Visio.InvisibleApp
$process=$app.ProcessID
$document=$null
function Get-State($page) {
 $list=@()
 function Add-Shape($shape,$parent) {
  $entry=[ordered]@{name=($shape.Name -replace '\.\d+$','');parent=$parent;index=$shape.Index;layers=$shape.CellsU('LayerMember').FormulaU
   pinX=[math]::Round($shape.CellsU('PinX').ResultIU,4);pinY=[math]::Round($shape.CellsU('PinY').ResultIU,4)
   width=[math]::Round($shape.CellsU('Width').ResultIU,4);height=[math]::Round($shape.CellsU('Height').ResultIU,4)
   angle=[math]::Round($shape.CellsU('Angle').ResultIU,4);flipX=$shape.CellsU('FlipX').ResultIU;fill=$shape.CellsU('FillForegnd').FormulaU;pattern=$shape.CellsU('FillPattern').FormulaU}
  $script:list+=$entry
  if($shape.Type -eq 2){ foreach($child in $shape.Shapes){ Add-Shape $child ($shape.Name -replace '\.\d+$','') } }
 }
 $script:list=@()
 foreach($shape in $page.Shapes){ Add-Shape $shape '' }
 [ordered]@{width=[math]::Round($page.PageSheet.CellsU('PageWidth').ResultIU,4);height=[math]::Round($page.PageSheet.CellsU('PageHeight').ResultIU,4);shapes=$script:list}
}
try {
 $app.AlertResponse=7
 $app.EventsEnabled=0
 $document=$app.Documents.Add('')
 $document.Creator=''; $document.Company=''
 $source=$document.Pages.Item(1)
 $source.Name='source'
 $source.PageSheet.CellsU('PageWidth').FormulaU='10 in'
 $source.PageSheet.CellsU('PageHeight').FormulaU='8 in'
 $source.Layers.Add('Hidden') | Out-Null
 $source.Layers.Add('Shown') | Out-Null
 $source.Layers.Item(1).CellsC(4).FormulaU='0'
 function New-Box($name,$x,$y,$w,$h,$layer) {
  $box=$source.DrawRectangle($x,$y,$x+$w,$y+$h); $box.Name=$name
  if($layer){ $box.CellsU('LayerMember').FormulaU='"'+$layer+'"' }
  $box
 }
 $plain=New-Box 'plain' 4 3 1 1 ''
 $hiddenPlain=New-Box 'hidden-plain' 8 1 1 1 '0'
 $shows=New-Box 'shows' 1 5 1 1 ''; $hides=New-Box 'hides' 2.5 6 0.5 0.5 '0'
 $selection=$source.CreateSelection(0); $selection.Select($shows,2); $selection.Select($hides,2)
 $group=$selection.Group(); $group.Name='group'; $group.CellsU('LayerMember').FormulaU='"0"'; $group.Shapes.Item(1).CellsU('LayerMember').FormulaU='""'; $group.Shapes.Item(2).CellsU('LayerMember').FormulaU='"0"'
 $results=[ordered]@{}
 $results['source']=Get-State $source
 $script:number=0
 function Invoke-Case($name,[scriptblock]$run) {
  $page=$source.Duplicate(); $page.Name=$name
  $find=@{}; foreach($shape in $page.Shapes){ $find[($shape.Name -replace '\.\d+$','')]=$shape }
  $note=$null
  try { $note=& $run $page $find } catch { $note="refused: $($_.Exception.Message)" }
  $results[$name]=[ordered]@{note=$note;after=(Get-State $page)}
 }
 function New-Selection($page,$items) { $s=$page.CreateSelection(0); foreach($item in $items){ $s.Select($item,2) }; ,$s }
 Invoke-Case 'select' { param($page,$find) (New-Selection $page @($find['group'])).Count }
 Invoke-Case 'select-hidden-plain' { param($page,$find) (New-Selection $page @($find['hidden-plain'])).Count }
 Invoke-Case 'window-select' { param($page,$find) $w=$app.ActiveWindow; if(-not $w){return 'no window'}; $w.Page=$page; $w.DeselectAll(); $w.Select($find['group'],2); $a=$w.Selection.Count; $w.DeselectAll(); $w.SelectAll(); "$a all:$($w.Selection.Count)" }
 Invoke-Case 'move' { param($page,$find) (New-Selection $page @($find['group'])).Move(1,0.5) }
 Invoke-Case 'fill-style' { param($page,$find) $s=New-Selection $page @($find['group']); $s.FillStyle='None' }
 Invoke-Case 'group' { param($page,$find) $g=(New-Selection $page @($find['group'],$find['plain'])).Group(); $g.Name='outer'; $g.Shapes.Count }
 Invoke-Case 'group-hidden-plain' { param($page,$find) $g=(New-Selection $page @($find['hidden-plain'],$find['plain'])).Group(); $g.Name='outer'; $g.Shapes.Count }
 Invoke-Case 'ungroup' { param($page,$find) (New-Selection $page @($find['group'])).Ungroup() }
 Invoke-Case 'rotate' { param($page,$find) (New-Selection $page @($find['group'])).Rotate90() }
 Invoke-Case 'flip' { param($page,$find) (New-Selection $page @($find['group'])).FlipHorizontal() }
 Invoke-Case 'front' { param($page,$find) (New-Selection $page @($find['plain'])).BringToFront(); (New-Selection $page @($find['group'])).BringToFront() }
 Invoke-Case 'back' { param($page,$find) (New-Selection $page @($find['group'])).SendToBack() }
 Invoke-Case 'align' { param($page,$find) (New-Selection $page @($find['plain'],$find['group'])).Align(1,0) }
 Invoke-Case 'duplicate' { param($page,$find) (New-Selection $page @($find['group'])).Duplicate(); $page.Shapes.Count }
 Invoke-Case 'fit' { param($page,$find) $page.ResizeToFitContents() }
 Invoke-Case 'fit-without-plain' { param($page,$find) $find['plain'].Delete(); $find['hidden-plain'].Delete(); $page.ResizeToFitContents() }
 Invoke-Case 'fit-only-hidden' { param($page,$find) $find['group'].Shapes.Item(1).CellsU('LayerMember').FormulaU='"0"'; $page.ResizeToFitContents() }
 Invoke-Case 'glue' { param($page,$find) $line=$page.Drop($app.ConnectorToolDataObject,5,5); $line.Name='line'; $line.CellsU('BeginX').GlueTo($find['group'].CellsU('PinX')); $line.CellsU('EndX').GlueTo($find['plain'].CellsU('PinX')); $page.Connects.Count }
 Invoke-Case 'auto-connect' { param($page,$find) $find['plain'].AutoConnect($find['group'],0); $page.Connects.Count }
 Invoke-Case 'auto-connect-from' { param($page,$find) $find['group'].AutoConnect($find['plain'],2); $page.Connects.Count }
 Invoke-Case 'spatial' { param($page,$find) $r=@(); foreach($p in @(@('shows',1.5,5.5),@('between',2.2,5.2),@('hides',2.75,6.25),@('hidden-plain',8.5,1.5))){ $f=$page.SpatialSearch($p[1],$p[2],6,0,0); $r+="$($p[0]):"+((@($f | ForEach-Object { $_.Name }) ) -join ',') }; $r -join ' ' }
 $document.SaveAs((Join-Path $directory 'hidden-groups.vsdx')) | Out-Null
 foreach($name in @($results.Keys)){ if($results[$name].note -isnot [string] -and $results[$name].note -isnot [int]){ if($results[$name].Contains('note')){ $results[$name].Remove('note') } } }
 $results | ConvertTo-Json -Depth 8 | Set-Content (Join-Path $directory 'hidden-groups.json') -Encoding utf8
} finally { if($document){$document.Saved=$true;$document.Close()};$app.Quit() }
Write-Output "$directory (process $process)"
