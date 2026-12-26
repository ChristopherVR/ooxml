param([string]$OutputDirectory = (Join-Path $env:TEMP ('visio-layer-visibility-' + [guid]::NewGuid().ToString('N'))))
# Which shapes Visio paints when their layers disagree. Owned native Visio PNG/PDF oracle; no user instance is accessed.
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
$directory=[IO.Path]::GetFullPath($OutputDirectory)
if ((Test-Path -LiteralPath $directory) -and @(Get-ChildItem -LiteralPath $directory).Count) { throw 'Use a fresh output directory to avoid native overwrite dialogs.' }
if(-not (Test-Path -LiteralPath $directory)){New-Item -ItemType Directory -Path $directory | Out-Null}
# Rows 0 and 1 are visible, 2 and 3 hidden, 4 visible but not printable; no row 9 exists.
$single=[ordered]@{
 'unlayered'=''; 'visible'='0'; 'hidden'='2'; 'visible-visible'='0;1'; 'visible-hidden'='0;2'; 'hidden-visible'='2;0'
 'hidden-hidden'='2;3'; 'visible-hidden-hidden'='0;2;3'; 'missing'='9'; 'visible-missing'='0;9'; 'hidden-missing'='2;9'
 'non-printing'='4'; 'visible-non-printing'='0;4'; 'hidden-non-printing'='2;4'
}
# Group membership, then the memberships of its two members.
$groups=[ordered]@{
 'group-visible'=@('0','0','2'); 'group-hidden'=@('2','0',''); 'group-hidden-hidden'=@('2','2','0;2')
 'group-unlayered'=@('','2','0;2'); 'group-mixed'=@('0;2','2','0;2'); 'group-missing'=@('9','','2')
 'group-hidden-missing'=@('2','9','1')
}
$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
try {
 $app.AlertResponse=7
 $app.EventsEnabled=0
 $document=$app.Documents.Add('')
 $document.Creator=''; $document.Company=''
 $page=$document.Pages.Item(1)
 $page.PageSheet.CellsU('PageWidth').FormulaU='8 in'
 $page.PageSheet.CellsU('PageHeight').FormulaU='6 in'
 foreach($name in 'Visible A','Visible B','Hidden A','Hidden B','Screen only') { $page.Layers.Add($name) | Out-Null }
 $page.Layers.Item(3).CellsC(4).FormulaU='0'
 $page.Layers.Item(4).CellsC(4).FormulaU='0'
 $page.Layers.Item(5).CellsC(5).FormulaU='0'
 # The frame keeps the exported rectangle at the page size whatever is hidden.
 $frame=$page.DrawRectangle(0,0,8,6)
 $frame.CellsU('FillPattern').FormulaU='0'
 $frame.CellsU('LineColor').FormulaU='RGB(200,200,200)'
 function New-Box($x,$y,$w,$h,$color) {
  $box=$page.DrawRectangle($x,$y,$x+$w,$y+$h)
  $box.CellsU('FillForegnd').FormulaU=$color
  $box.CellsU('LinePattern').FormulaU='0'
  $box
 }
 $probes=@()
 $index=0
 foreach($name in $single.Keys) {
  $x=0.25+($index%7)*1.1; $y=4.75-[math]::Floor($index/7)*1
  $shape=New-Box $x $y 0.8 0.6 'RGB(0,128,0)'
  $shape.Name=$name
  if($single[$name]) { $shape.CellsU('LayerMember').FormulaU='"'+$single[$name]+'"' }
  $probes += @{name=$name;shape=$shape;color='0,128,0';x=$x+0.4;y=$y+0.3}
  $index++
 }
 $index=0
 foreach($name in $groups.Keys) {
  $x=0.25+($index%7)*1.1; $y=2.5
  $left=New-Box $x $y 0.3 0.6 'RGB(0,0,255)'
  $right=New-Box ($x+0.5) $y 0.3 0.6 'RGB(255,0,0)'
  $selection=$page.CreateSelection(0)
  $selection.Select($left,2); $selection.Select($right,2)
  $group=$selection.Group()
  $group.Name=$name
  # A filled rectangle of the group's own, behind its members.
  $group.AddSection(10) | Out-Null
  $group.AddRow(10,0,137) | Out-Null
  $group.AddRow(10,1,138) | Out-Null
  foreach($row in 2..5) { $group.AddRow(10,$row,139) | Out-Null }
  $points=@(@('0','0'),@('Width','0'),@('Width','Height'),@('0','Height'),@('0','0'))
  foreach($row in 1..5) {
   $group.CellsSRC(10,$row,0).FormulaU=$points[$row-1][0]
   $group.CellsSRC(10,$row,1).FormulaU=$points[$row-1][1]
  }
  # Behind the members, so each part can be probed.
  $group.CellsU('DisplayMode').FormulaU='1'
  $group.CellsSRC(10,0,0).FormulaU='0'
  $group.CellsU('FillPattern').FormulaU='1'
  $group.CellsU('FillForegnd').FormulaU='RGB(255,192,0)'
  $group.CellsU('LinePattern').FormulaU='0'
  $members=@($group,$group.Shapes.Item(1),$group.Shapes.Item(2))
  foreach($part in 0..2) {
   $members[$part].CellsU('LayerMember').FormulaU='"'+$groups[$name][$part]+'"'
  }
  $probes += @{name="$name/own";shape=$group;color='255,192,0';x=$x+0.4;y=$y+0.3}
  $probes += @{name="$name/first";shape=$members[1];color='0,0,255';x=$x+0.15;y=$y+0.3}
  $probes += @{name="$name/second";shape=$members[2];color='255,0,0';x=$x+0.65;y=$y+0.3}
  $index++
 }
 # A hidden group inside a hidden group, with a member on a visible layer.
 $deep=New-Box 1.35 1.25 0.8 0.6 'RGB(0,0,255)'
 $inner=New-Box 2.45 1.25 0.8 0.6 'RGB(0,0,255)'
 $selection=$page.CreateSelection(0); $selection.Select($inner,2); $selection.Select($deep,2)
 $middle=$selection.Group()
 $side=New-Box 3.55 1.25 0.8 0.6 'RGB(255,0,0)'
 $selection=$page.CreateSelection(0); $selection.Select($middle,2); $selection.Select($side,2)
 $outer=$selection.Group(); $outer.Name='nested'
 $outer.CellsU('LayerMember').FormulaU='"2"'
 $middle=$outer.Shapes.Item(1); $side=$outer.Shapes.Item(2)
 $middle.CellsU('LayerMember').FormulaU='"3"'; $side.CellsU('LayerMember').FormulaU='"2"'
 $deep=$middle.Shapes.Item(1); $inner=$middle.Shapes.Item(2)
 $deep.CellsU('LayerMember').FormulaU='"0"'; $inner.CellsU('LayerMember').FormulaU='""'
 $probes += @{name='nested/visible';shape=$deep;color='0,0,255';x=1.75;y=1.55}
 $probes += @{name='nested/unlayered';shape=$inner;color='0,0,255';x=2.85;y=1.55}
 $probes += @{name='nested/hidden';shape=$side;color='255,0,0';x=3.95;y=1.55}
 # A shape's own Non-printing behaviour, for comparison with a layer that does not print.
 $own=New-Box 0.25 1.25 0.8 0.6 'RGB(0,128,0)'
 $own.Name='non-printing-shape'
 $own.CellsU('NonPrinting').FormulaU='1'
 $probes += @{name='non-printing-shape';shape=$own;color='0,128,0';x=0.65;y=1.55}
 $png=Join-Path $directory 'layer-visibility.png'
 $page.Export($png)
 $page.Export((Join-Path $directory 'layer-visibility.svg'))
 $document.ExportAsFixedFormat(1,(Join-Path $directory 'layer-visibility.pdf'),1,0)
 $selectable=@()
 $window=$null
 if($app.Windows.Count){ $window=$app.Windows.Item(1); $window.SelectAll(); foreach($shape in $window.Selection){ $selectable += $shape.Name } }
 $bitmap=[Drawing.Bitmap]::new($png)
 $record=@()
 try {
  foreach($probe in $probes) {
   $pixel=$bitmap.GetPixel([int]($probe.x/8*$bitmap.Width),[int]((6-$probe.y)/6*$bitmap.Height))
   $color='{0},{1},{2}' -f $pixel.R,$pixel.G,$pixel.B
   $record += [ordered]@{name=$probe.name;layerMember=$probe.shape.CellsU('LayerMember').FormulaU.Trim('"');painted=($color -eq $probe.color)}
  }
 } finally { $bitmap.Dispose() }
 $document.SaveAs((Join-Path $directory 'layer-visibility.vsdx')) | Out-Null
 [ordered]@{application='Microsoft Visio';version=$app.Version;cases=$record;selectedBySelectAll=$selectable} | ConvertTo-Json -Depth 8 | Set-Content (Join-Path $directory 'evidence.json') -Encoding utf8
} finally { if($document){$document.Saved=$true;$document.Close()};$app.Quit() }
Write-Output $directory
