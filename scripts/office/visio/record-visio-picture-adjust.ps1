param([string]$OutputDirectory = (Join-Path $env:TEMP ('visio-picture-adjust-' + [guid]::NewGuid().ToString('N'))))
# How Visio paints the Image Properties cells of a picture. Owned native Visio PNG oracle over a generated picture.
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
$directory=[IO.Path]::GetFullPath($OutputDirectory)
if ((Test-Path -LiteralPath $directory) -and @(Get-ChildItem -LiteralPath $directory).Count) { throw 'Use a fresh output directory to avoid native overwrite dialogs.' }
if(-not (Test-Path -LiteralPath $directory)){New-Item -ItemType Directory -Path $directory | Out-Null}
# 128 by 96 pixels in four bands: a grey ramp, sixteen colours, sharp edges and lines, opacity.
$patches=@(@(255,0,0),@(0,255,0),@(0,0,255),@(255,255,0),@(0,255,255),@(255,0,255),@(200,40,40),@(40,160,60),@(40,80,220),@(240,190,30),@(128,64,32),@(32,64,128),@(230,200,180),@(90,120,90),@(255,255,255),@(0,0,0))
$png=Join-Path $directory 'chart.png'
$jpeg=Join-Path $directory 'chart.jpg'
$bitmap=[Drawing.Bitmap]::new(128,96,[Drawing.Imaging.PixelFormat]::Format32bppArgb)
$opaque=[Drawing.Bitmap]::new(128,96,[Drawing.Imaging.PixelFormat]::Format24bppRgb)
foreach($y in 0..95) { foreach($x in 0..127) {
 $alpha=255
 if($y -lt 24) { $color=@((2*$x),(2*$x),(2*$x)) }
 elseif($y -lt 48) { $color=$patches[$x -shr 3] }
 elseif($y -lt 72) {
  $value=if($x -lt 24){0}elseif($x -lt 48){255}elseif($x -lt 72){64}elseif($x -lt 96){192}elseif($x -eq 112){255}else{0}
  $color=@($value,$value,$value)
 }
 elseif($x -lt 48) { $color=@(200,40,40); $alpha=128 }
 elseif($x -lt 64) { $color=@(64,64,64); $alpha=128 }
 else { $color=@(0,0,0); $alpha=4*($x-64) }
 $bitmap.SetPixel($x,$y,[Drawing.Color]::FromArgb($alpha,$color[0],$color[1],$color[2]))
 $opaque.SetPixel($x,$y,[Drawing.Color]::FromArgb($color[0],$color[1],$color[2]))
} }
$bitmap.Save($png); $bitmap.Dispose()
$codec=[Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object MimeType -eq 'image/jpeg'
$quality=[Drawing.Imaging.EncoderParameters]::new(1)
$quality.Param[0]=[Drawing.Imaging.EncoderParameter]::new([Drawing.Imaging.Encoder]::Quality,[long]95)
$opaque.Save($jpeg,$codec,$quality); $opaque.Dispose()

$cases=@(@{name='neutral';cells=@{}})
foreach($value in 0.1,0.25,0.4,0.6,0.75,0.9) { $cases+=@{name="brightness $value";cells=@{Brightness=$value}} }
foreach($value in 0,0.25,0.4,0.6,0.75,0.9,1) { $cases+=@{name="contrast $value";cells=@{Contrast=$value}} }
foreach($value in 0,0.25,0.5,2,4) { $cases+=@{name="gamma $value";cells=@{Gamma=$value}} }
$cases+=@{name='transparency 0.5';cells=@{Transparency=0.5}}
foreach($value in 0.1,0.5,1) { $cases+=@{name="blur $value";cells=@{Blur=$value}} }
foreach($value in 0.1,0.3,0.4,0.55,0.7,1) { $cases+=@{name="sharpen $value";cells=@{Sharpen=$value}} }
$cases+=@{name='denoise 0.1';cells=@{Denoise=0.1}},@{name='denoise 1';cells=@{Denoise=1}}
$cases+=@{name='brightness 0.75, contrast 0.75';cells=@{Brightness=0.75;Contrast=0.75}}
$cases+=@{name='brightness 0.25, contrast 0.75';cells=@{Brightness=0.25;Contrast=0.75}}
$cases+=@{name='brightness 0.75, gamma 2';cells=@{Brightness=0.75;Gamma=2}}
$cases+=@{name='contrast 0.75, gamma 2';cells=@{Contrast=0.75;Gamma=2}}
$cases+=@{name='brightness, contrast, gamma and transparency';cells=@{Brightness=0.6;Contrast=0.7;Gamma=1.5;Transparency=0.3}}
$cases+=@{name='denoise, blur, sharpen and contrast';cells=@{Denoise=1;Blur=0.5;Sharpen=0.5;Contrast=0.25}}
$cases+=@{name='outside 0 to 1';cells=@{Brightness=1.5;Contrast=-0.5;Blur=2;Sharpen=-1;Denoise=3;Transparency=1.5}}
$cases+=@{name='jpeg, brightness 0.75, gamma 2';jpeg=$true;cells=@{Brightness=0.75;Gamma=2}}
$cases+=@{name='jpeg, blur 1';jpeg=$true;cells=@{Blur=1}}
$cases+=@{name='from the master';master=$true;cells=@{}}
$cases+=@{name='over the master';master=$true;cells=@{Brightness=0.5}}
$cases+=@{name='coloured layer';layer=$true;cells=@{Brightness=0.75}}
$cases+=@{name='cropped';crop=$true;cells=@{Brightness=0.75}}
$cases+=@{name='clipped';clip=$true;cells=@{Gamma=2}}

$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
$columns=6
try {
 $app.AlertResponse=7
 $app.EventsEnabled=0
 $document=$app.Documents.Add('')
 $document.Creator=''; $document.Company=''
 $page=$document.Pages.Item(1)
 $height=[math]::Ceiling($cases.Count/$columns)*1.1+0.1
 $page.PageSheet.CellsU('PageWidth').FormulaU='8.6 in'
 $page.PageSheet.CellsU('PageHeight').FormulaU="$height in"
 $frame=$page.DrawRectangle(0,0,8.6,$height)
 $frame.CellsU('FillForegnd').FormulaU='RGB(255,255,255)'
 $frame.CellsU('LinePattern').FormulaU='0'
 $master=$null
 $record=@(); $index=0
 foreach($case in $cases) {
  if($case.master) {
   if(-not $master) {
    $source=$page.Import($png)
    $source.CellsU('LockAspect').FormulaU='0'
    $source.CellsU('Width').FormulaU='1.28 in'; $source.CellsU('Height').FormulaU='0.96 in'
    $source.CellsU('Brightness').FormulaU='0.7'; $source.CellsU('Gamma').FormulaU='1.5'
    $master=$document.Masters.Drop($source,0,0)
    $source.Delete()
   }
   $shape=$page.Drop($master,1,1)
  } else { $shape=$page.Import($(if($case.jpeg){$jpeg}else{$png})) }
  $shape.Name=$case.name
  if(-not $case.master) {
   $shape.CellsU('LockAspect').FormulaU='0'
   $shape.CellsU('Width').FormulaU='1.28 in'; $shape.CellsU('Height').FormulaU='0.96 in'
  }
  $left=0.1+($index%$columns)*1.4; $top=$height-0.1-[math]::Floor($index/$columns)*1.1
  $shape.CellsU('PinX').FormulaU="$($left+0.64) in"; $shape.CellsU('PinY').FormulaU="$($top-0.48) in"
  foreach($cell in @($case.cells.Keys)) { $shape.CellsU($cell).FormulaU=[string]$case.cells[$cell] }
  if($case.layer) {
   $layer=$page.Layers.Add('Coloured')
   $layer.CellsC(2).FormulaU='RGB(0,128,0)'
   $layer.Add($shape,0)
  }
  if($case.crop) {
   # The middle half of the picture at twice its size.
   $crop=@('-Width*0.5','-Height*0.5','Width*2','Height*2')
   $names=@('ImgOffsetX','ImgOffsetY','ImgWidth','ImgHeight')
   foreach($part in 0..3) { $shape.CellsU($names[$part]).FormulaForceU=$crop[$part] }
  }
  if($case.clip) {
   if($shape.SectionExists(10,0)) { $shape.DeleteSection(10) }
   $shape.AddSection(10) | Out-Null; $shape.AddRow(10,0,137) | Out-Null; $shape.AddRow(10,1,143) | Out-Null
   $formulas=@('Width*0.5','Height*0.5','Width','Height*0.5','Width*0.5','Height')
   foreach($part in 0..5) { $shape.CellsSRC(10,1,$part).FormulaU=$formulas[$part] }
   $shape.CellsU('ClippingPath').FormulaU='"Geometry1.Path"'
  }
  $record += [ordered]@{name=$case.name;left=[int](400*$left);top=[int](400*($height-$top))}
  $index++
 }
 # A small export to look at, and the one that is measured.
 $app.Settings.SetRasterExportResolution(3,100,100,0)
 $page.Export((Join-Path $directory 'picture-adjust.png'))
 $app.Settings.SetRasterExportResolution(3,400,400,0)
 $page.Export((Join-Path $directory 'measured.png'))
 $image=[Drawing.Bitmap]::new((Join-Path $directory 'measured.png'))
 # The colour at the middle of a pixel of the picture, which four by four pixels of the export show.
 function Read-Pixel($entry,[int]$x,[int]$y) { $image.GetPixel($entry.left+4*$x+2,$entry.top+4*$y+2) }
 try {
  foreach($entry in $record) {
   $entry.ramp=@(foreach($x in @(4..15 | ForEach-Object { 8*$_ })) { (Read-Pixel $entry $x 12).R })
   $entry.patches=@(foreach($patch in 0..15) { $pixel=Read-Pixel $entry (8*$patch+4) 36; ,@($pixel.R,$pixel.G,$pixel.B) })
   $entry.edge=@(foreach($x in 60..83) { (Read-Pixel $entry $x 60).R })
   $entry.see=@(foreach($x in 24,56,80,96,112) { (Read-Pixel $entry $x 84).R })
   $entry.Remove('left'); $entry.Remove('top')
  }
 } finally { $image.Dispose() }
 $document.SaveAs((Join-Path $directory 'picture-adjust.vsdx')) | Out-Null
 [ordered]@{application='Microsoft Visio';version=$app.Version;cases=$record} | ConvertTo-Json -Depth 8 -Compress | Set-Content (Join-Path $directory 'evidence.json') -Encoding utf8
} finally { if($document){$document.Saved=$true;$document.Close()};$app.Quit() }
Write-Output $directory
