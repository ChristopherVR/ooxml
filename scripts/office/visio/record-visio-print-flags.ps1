param([string]$OutputDirectory = (Join-Path $env:TEMP ('visio-print-flags-' + [guid]::NewGuid().ToString('N'))))
# What the print flags leave out of Visio's PNG, SVG, PDF and printed output. Owned native Visio oracle; no user
# instance is accessed. The colours in the outputs are read by whoever runs it: see print-flags-native.md.
$ErrorActionPreference='Stop'
$directory=[IO.Path]::GetFullPath($OutputDirectory)
if ((Test-Path -LiteralPath $directory) -and @(Get-ChildItem -LiteralPath $directory).Count) { throw 'Use a fresh output directory to avoid native overwrite dialogs.' }
if(-not (Test-Path -LiteralPath $directory)){New-Item -ItemType Directory -Path $directory | Out-Null}
if(Get-Process VISIO -ErrorAction SilentlyContinue) { throw 'Visio is running; it shares one instance.' }
# Row 0 shows and prints, 1 shows only, 2 prints only, 3 does neither; no row 9 exists.
$single=[ordered]@{
 'unlayered'='','0'; 'both'='0','0'; 'shows'='1','0'; 'prints'='2','0'; 'neither'='3','0'
 'both-shows'='0;1','0'; 'shows-prints'='1;2','0'; 'shows-neither'='1;3','0'; 'missing'='9','0'
 'shows-missing'='1;9','0'; 'neither-missing'='3;9','0'; 'own'='','1'; 'both-own'='0','1'; 'prints-own'='2','1'
}
# Membership and NonPrinting of the group, then of its two members.
$groups=[ordered]@{
 'group-shows'=@('1','0','','0','1','0'); 'group-prints'=@('2','0','2','0','3','0'); 'group-neither'=@('3','0','','0','0','0')
 'group-own'=@('','1','','0','0','0'); 'group-member-own'=@('','0','','1','','0'); 'group-both-own'=@('0','1','2','0','0','1')
}
$app=New-Object -ComObject Visio.InvisibleApp
$process=$app.ProcessID
$document=$null
try {
 $app.AlertResponse=7
 $app.EventsEnabled=0
 $document=$app.Documents.Add('')
 $document.Creator=''; $document.Company=''
 $page=$document.Pages.Item(1)
 $page.PageSheet.CellsU('PageWidth').FormulaU='8 in'
 $page.PageSheet.CellsU('PageHeight').FormulaU='6 in'
 foreach($name in 'Both','Shows','Prints','Neither') { $page.Layers.Add($name) | Out-Null }
 foreach($row in 3,4) { $page.Layers.Item($row).CellsC(4).FormulaU='0' }
 foreach($row in 2,4) { $page.Layers.Item($row).CellsC(5).FormulaU='0' }
 # The frame keeps the exported rectangle at the page size whatever is left out.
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
  if($single[$name][0]) { $shape.CellsU('LayerMember').FormulaU='"'+$single[$name][0]+'"' }
  $shape.CellsU('NonPrinting').FormulaU=$single[$name][1]
  $probes += [ordered]@{name=$name;color='0,128,0';x=$x+0.4;y=$y+0.3}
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
  $group.AddSection(10) | Out-Null
  $group.AddRow(10,0,137) | Out-Null
  $group.AddRow(10,1,138) | Out-Null
  foreach($row in 2..5) { $group.AddRow(10,$row,139) | Out-Null }
  $points=@(@('0','0'),@('Width','0'),@('Width','Height'),@('0','Height'),@('0','0'))
  foreach($row in 1..5) {
   $group.CellsSRC(10,$row,0).FormulaU=$points[$row-1][0]
   $group.CellsSRC(10,$row,1).FormulaU=$points[$row-1][1]
  }
  $group.CellsU('DisplayMode').FormulaU='1'
  $group.CellsSRC(10,0,0).FormulaU='0'
  $group.CellsU('FillPattern').FormulaU='1'
  $group.CellsU('FillForegnd').FormulaU='RGB(255,192,0)'
  $group.CellsU('LinePattern').FormulaU='0'
  $members=@($group,$group.Shapes.Item(1),$group.Shapes.Item(2))
  foreach($part in 0..2) {
   $members[$part].CellsU('LayerMember').FormulaU='"'+$groups[$name][2*$part]+'"'
   $members[$part].CellsU('NonPrinting').FormulaU=$groups[$name][2*$part+1]
  }
  $probes += [ordered]@{name="$name/own";color='255,192,0';x=$x+0.4;y=$y+0.3}
  $probes += [ordered]@{name="$name/first";color='0,0,255';x=$x+0.15;y=$y+0.3}
  $probes += [ordered]@{name="$name/second";color='255,0,0';x=$x+0.65;y=$y+0.3}
  $index++
 }
 $document.SaveAs((Join-Path $directory 'print-flags.vsdx')) | Out-Null
 $page.Export((Join-Path $directory 'print-flags.png'))
 $page.Export((Join-Path $directory 'print-flags.svg'))
 $document.ExportAsFixedFormat(1,(Join-Path $directory 'print-flags.pdf'),1,0)
 # To a file, on a printer named for this call only.
 $printed=$null
 try { $document.PrintOut(0,1,-1,$false,'Microsoft Print to PDF',$true,(Join-Path $directory 'printed.pdf'),1,$false,$false); $printed='printed.pdf' } catch { $printed="$_" }
 [ordered]@{application='Microsoft Visio';version=$app.Version;printed=$printed;probes=$probes} | ConvertTo-Json -Depth 8 | Set-Content (Join-Path $directory 'probes.json') -Encoding utf8
} finally { if($document){$document.Saved=$true;$document.Close()};$app.Quit() }
Write-Output "$directory (process $process)"
