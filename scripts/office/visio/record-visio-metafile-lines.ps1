param([string]$OutputDirectory = (Join-Path $env:TEMP ('visio-metafile-lines-' + [guid]::NewGuid().ToString('N'))))
# How wide Visio draws the lines of a metafile picture that is shown smaller or larger than it was drawn.
# Owned native Visio PNG oracle over a generated picture; only the exported pixels are measured.
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
$directory=[IO.Path]::GetFullPath($OutputDirectory)
if ((Test-Path -LiteralPath $directory) -and @(Get-ChildItem -LiteralPath $directory).Count) { throw 'Use a fresh output directory to avoid native overwrite dialogs.' }
if(-not (Test-Path -LiteralPath $directory)){New-Item -ItemType Directory -Path $directory | Out-Null}

# An enhanced metafile of 1000 by 500 pixels of 0.1 mm: lines of six pens, three filled bars, and a
# grille of upright and level lines one pixel wide.
$records=[Collections.Generic.List[byte[]]]::new()
function Add-Record([int]$type,[object[]]$values) {
 $stream=[IO.MemoryStream]::new(); $writer=[IO.BinaryWriter]::new($stream)
 $writer.Write($type); $writer.Write([int](8+4*$values.Count))
 foreach($value in $values) { $writer.Write([BitConverter]::ToInt32([BitConverter]::GetBytes([uint32]$value),0)) }
 $writer.Flush(); $records.Add($stream.ToArray())
}
function Add-Line($x0,$y0,$x1,$y1) { Add-Record 27 @($x0,$y0); Add-Record 54 @($x1,$y1) }
function Use-Pen([int]$width,[scriptblock]$draw) {
 Add-Record 38 @(1,0,$width,0,0); Add-Record 37 @(1); & $draw
 Add-Record 37 @([uint32]2147483655); Add-Record 40 @(1)
}
$pens=@(@(0,50),@(1,110),@(2,170),@(5,230),@(10,290),@(20,360))
$bars=@(@(1,430),@(5,480),@(10,530))
foreach($pen in $pens) { Use-Pen $pen[0] { Add-Line $pen[1] 40 $pen[1] 460 } }
Use-Pen 1 {
 foreach($index in 0..60) { $x=600+6*$index; Add-Line $x 40 $x 240 }
 foreach($index in 0..30) { $y=270+6*$index; Add-Line 600 $y 960 $y }
}
# Bars: no pen, a black brush. Visio fills such a rectangle to its far edge.
Add-Record 37 @([uint32]2147483656); Add-Record 37 @([uint32]2147483652)
foreach($bar in $bars) { Add-Record 43 @($bar[1],40,($bar[1]+$bar[0]),460) }
Add-Record 14 @(0,16,20)
$bytes=88; foreach($record in $records) { $bytes+=$record.Length }
$count=$records.Count+1
$body=$records.ToArray(); $records.Clear()
Add-Record 1 @(0,0,999,499,0,0,10000,5000,0x464D4520,0x10000,$bytes,$count,2,0,0,0,1000,1000,100,100)
$vector=Join-Path $directory 'lines.emf'
$file=[IO.File]::Create($vector)
try { foreach($record in @($records[0])+$body) { $file.Write($record,0,$record.Length) } } finally { $file.Dispose() }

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
 $frame=$page.DrawRectangle(0,0,8,6)
 $frame.CellsU('FillPattern').FormulaU='0'; $frame.CellsU('LineColor').FormulaU='RGB(200,200,200)'
 $cases=@(
  @{name='natural';x=2.2;y=4.8;w=4;h=2},
  @{name='half';x=5.5;y=5.2;w=2;h=1},
  @{name='quarter';x=7.3;y=5.4;w=1;h=0.5},
  @{name='wide';x=2.2;y=3.2;w=4;h=0.5},
  @{name='tall';x=5;y=2.8;w=0.5;h=3},
  @{name='turned';x=6.6;y=3;w=2;h=1;angle=30},
  @{name='enlarged';x=2.2;y=1.5;w=4;h=2;cropped=$true}
 )
 $pictures=@()
 foreach($case in $cases) {
  $shape=$page.Import($vector)
  $shape.Name=$case.name
  $shape.CellsU('LockAspect').FormulaU='0'
  $shape.CellsU('Width').FormulaU="$($case.w) in"; $shape.CellsU('Height').FormulaU="$($case.h) in"
  $shape.CellsU('PinX').FormulaU="$($case.x) in"; $shape.CellsU('PinY').FormulaU="$($case.y) in"
  if($case.angle) { $shape.CellsU('Angle').FormulaU="$($case.angle) deg" }
  # The left quarter of the picture at four times its size.
  if($case.cropped) { $shape.CellsU('ImgWidth').FormulaForceU='Width*4'; $shape.CellsU('ImgHeight').FormulaForceU='Height*4'; $shape.CellsU('ImgOffsetY').FormulaForceU='-Height*1.5' }
  $pictures+=[ordered]@{name=$case.name;shapeId=[string]$shape.ID;x=$case.x;y=$case.y;width=$case.w;height=$case.h}
 }
 # Ordinary lines follow the same rule.
 $weights=@(0,0.1,0.24,0.5,1,1.25,2)
 $lines=@()
 foreach($index in 0..($weights.Count-1)) {
  $x=6+0.25*$index
  $line=$page.DrawLine($x,0.3,$x,1.3)
  $line.CellsU('LineWeight').FormulaU=$weights[$index].ToString([Globalization.CultureInfo]::InvariantCulture)+' pt'
  $line.CellsU('LinePattern').FormulaU='1'; $line.CellsU('LineColor').FormulaU='RGB(0,0,0)'
  $lines+=[ordered]@{shapeId=[string]$line.ID;points=$weights[$index];x=$x}
 }
 $measured=@()
 foreach($dpi in 96,192) {
  $app.Settings.SetRasterExportResolution(3,[double]$dpi,[double]$dpi,0)
  $path=Join-Path $directory "metafile-lines-$dpi.png"
  $page.Export($path)
  $image=[Drawing.Bitmap]::new($path)
  try {
   # Black across a level cut at (x, y) inches, in pixels: how wide an upright line comes out.
   function Measure-Width($x,$y,$reach) {
    $row=[int]((6-$y)*$dpi); $sum=0.0
    foreach($column in [int][math]::Floor(($x-$reach)*$dpi)..[int][math]::Ceiling(($x+$reach)*$dpi)) { $sum+=(255-$image.GetPixel($column,$row).G)/255 }
    [math]::Round($sum,2)
   }
   foreach($picture in $pictures) {
    if($picture.name -in 'tall','turned','enlarged') { continue }
    $left=$picture.x-$picture.width/2
    $widths=foreach($item in $pens+$bars) { Measure-Width ($left+$item[1]/1000*$picture.width) $picture.y (0.024*$picture.width) }
    $measured+=[ordered]@{picture=$picture.name;dpi=$dpi;pixelsPerUnit=[math]::Round($picture.width*$dpi/1000,3);pens=@($widths[0..5]);bars=@($widths[6..8])}
   }
   # Two lines of the enlarged picture: pens of no width and of one unit, at 16 inches a thousand units.
   $widths=foreach($item in $pens[0..1]) { Measure-Width (0.2+$item[1]/1000*16) 1.5 0.2 }
   $measured+=[ordered]@{picture='enlarged';dpi=$dpi;pixelsPerUnit=[math]::Round(16*$dpi/1000,3);pens=@($widths)}
   $measured+=[ordered]@{picture='ordinary lines';dpi=$dpi;pens=@(foreach($line in $lines) { Measure-Width $line.x 0.8 0.1 })}
  } finally { $image.Dispose() }
 }
 # A second page of dashed lines, which are only widened when they have no width of their own.
 $second=$document.Pages.Add(); $second.Name='Dashes'
 $second.PageSheet.CellsU('PageWidth').FormulaU='8 in'; $second.PageSheet.CellsU('PageHeight').FormulaU='2 in'
 $frame=$second.DrawRectangle(0,0,8,2); $frame.CellsU('FillPattern').FormulaU='0'; $frame.CellsU('LineColor').FormulaU='RGB(200,200,200)'
 $dashes=@()
 foreach($index in 0..6) {
  $points=@(0,0.24,0.5,0.75,1,1.5,2)[$index]; $y=1.8-0.25*$index
  $line=$second.DrawLine(0.5,$y,7.5,$y)
  $line.CellsU('LineWeight').FormulaU=$points.ToString([Globalization.CultureInfo]::InvariantCulture)+' pt'
  $line.CellsU('LinePattern').FormulaU='2'; $line.CellsU('LineColor').FormulaU='RGB(0,0,0)'
  $dashes+=[ordered]@{shapeId=[string]$line.ID;points=$points;y=$y}
 }
 foreach($dpi in 96,192) {
  $app.Settings.SetRasterExportResolution(3,[double]$dpi,[double]$dpi,0)
  $path=Join-Path $directory "dashes-$dpi.png"
  $second.Export($path)
  $image=[Drawing.Bitmap]::new($path)
  try {
   # The mean black across each line, in pixels: its width by the share of it that is drawn.
   $means=foreach($dash in $dashes) {
    $middle=(2-$dash.y)*$dpi; $sum=0.0; $first=[int](1*$dpi); $last=[int](7*$dpi)-1
    foreach($column in $first..$last) { foreach($row in [int]($middle-0.06*$dpi)..[int]($middle+0.06*$dpi)) { $sum+=(255-$image.GetPixel($column,$row).G)/255 } }
    [math]::Round($sum/($last-$first+1),2)
   }
   $measured+=[ordered]@{picture='dashed lines';dpi=$dpi;pens=@($means)}
  } finally { $image.Dispose() }
 }
 $document.SaveAs((Join-Path $directory 'metafile-lines.vsdx')) | Out-Null
 # For looking at by hand: what the drawing keeps in print.
 $document.ExportAsFixedFormat(1,(Join-Path $directory 'metafile-lines.pdf'),1,0)
 [ordered]@{application='Microsoft Visio';version=$app.Version;pens=@($pens | ForEach-Object { $_[0] });bars=@($bars | ForEach-Object { $_[0] });pictures=$pictures;lines=$lines;dashes=$dashes;measured=$measured} |
  ConvertTo-Json -Depth 8 | Set-Content (Join-Path $directory 'evidence.json') -Encoding utf8
} finally { if($document){$document.Saved=$true;$document.Close()};$app.Quit() }
Write-Output $directory
