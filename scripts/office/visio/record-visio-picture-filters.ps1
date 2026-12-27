param([string]$OutputDirectory = (Join-Path $env:TEMP ('visio-picture-filters-' + [guid]::NewGuid().ToString('N'))))
# How Visio paints the Blur, Sharpen and Denoise cells of a noisy picture. Owned native Visio PNG oracle.
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
$directory=[IO.Path]::GetFullPath($OutputDirectory)
if ((Test-Path -LiteralPath $directory) -and @(Get-ChildItem -LiteralPath $directory).Count) { throw 'Use a fresh output directory to avoid native overwrite dialogs.' }
if(-not (Test-Path -LiteralPath $directory)){New-Item -ItemType Directory -Path $directory | Out-Null}
# 40 by 30 pixels: noise at the left, edges and single pixels at the right. The second one is see-through.
$width=40; $height=30
$script:seed=12345
function Next-Value([int]$limit) { $script:seed=($script:seed*1103+12347)%65521; $script:seed%$limit }
function Save-Noise([string]$path,[bool]$seeThrough,[int]$columns,[int]$rows) {
 $format=if($seeThrough){[Drawing.Imaging.PixelFormat]::Format32bppArgb}else{[Drawing.Imaging.PixelFormat]::Format24bppRgb}
 $bitmap=[Drawing.Bitmap]::new($columns,$rows,$format)
 foreach($y in 0..($rows-1)) { foreach($x in 0..($columns-1)) {
  $color=if($x -lt 24) { @((Next-Value 256),(Next-Value 256),(Next-Value 256)) }
   elseif($y -lt 10) { if($x -lt 32) {@(30,90,200)} else {@(220,160,40)} }
   elseif($y -lt 20) { if($x%5 -eq 2 -and $y%4 -eq 1) {@(255,255,255)} else {@(60,60,60)} }
   else { @((6*$x),(8*$y),(255-6*$x)) }
  $alpha=if(-not $seeThrough) {255} elseif($x -lt 12) {Next-Value 256} elseif($y -lt 15) {255} else {6*$x}
  $bitmap.SetPixel($x,$y,[Drawing.Color]::FromArgb($alpha,$color[0],$color[1],$color[2]))
 } }
 if($path -like '*.jpg') {
  $quality=[Drawing.Imaging.EncoderParameters]::new(1)
  $quality.Param[0]=[Drawing.Imaging.EncoderParameter]::new([Drawing.Imaging.Encoder]::Quality,[long]95)
  $codec=[Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object MimeType -eq 'image/jpeg'
  $bitmap.Save($path,$codec,$quality)
 } else { $bitmap.Save($path,[Drawing.Imaging.ImageFormat]::Png) }
 $bitmap.Dispose()
}
$noise=Join-Path $directory 'noise.png'; Save-Noise $noise $false $width $height
$glass=Join-Path $directory 'glass.png'; Save-Noise $glass $true $width $height
$small=Join-Path $directory 'small.png'; Save-Noise $small $false 9 9
$tall=Join-Path $directory 'tall.png'; Save-Noise $tall $false 9 30
$wide=Join-Path $directory 'wide.png'; Save-Noise $wide $false 40 9
$seven=Join-Path $directory 'seven.png'; Save-Noise $seven $false 7 7
$photo=Join-Path $directory 'photo.jpg'; Save-Noise $photo $false $width $height
$sizes=@{$small=@(9,9);$tall=@(9,30);$wide=@(40,9);$seven=@(7,7)}

$cases=@(@{name='neutral';cells=@{}})
foreach($value in 0.04,0.2,0.5,0.85,1) { $cases+=@{name="blur $value";cells=@{Blur=$value}} }
foreach($value in 0.1,0.2,0.4,0.55,0.7,1) { $cases+=@{name="sharpen $value";cells=@{Sharpen=$value}} }
$cases+=@{name='denoise 1';cells=@{Denoise=1}}
$cases+=@{name='blur and sharpen';cells=@{Blur=0.6;Sharpen=0.6}}
$cases+=@{name='denoise and blur';cells=@{Denoise=0.3;Blur=0.4}}
$cases+=@{name='denoise and sharpen';cells=@{Denoise=0.3;Sharpen=0.9}}
$cases+=@{name='all three';cells=@{Denoise=1;Blur=0.3;Sharpen=1}}
$cases+=@{name='all three and colours';cells=@{Denoise=1;Blur=0.3;Sharpen=1;Brightness=0.6;Contrast=0.7;Gamma=1.5}}
$cases+=@{name='glass neutral';file=$glass;cells=@{}}
$cases+=@{name='glass blur';file=$glass;cells=@{Blur=0.7}}
$cases+=@{name='glass sharpen';file=$glass;cells=@{Sharpen=0.7}}
$cases+=@{name='glass denoise';file=$glass;cells=@{Denoise=1}}
$cases+=@{name='small blur 1';file=$small;cells=@{Blur=1}}
$cases+=@{name='tall blur 1';file=$tall;cells=@{Blur=1}}
$cases+=@{name='wide blur 1';file=$wide;cells=@{Blur=1}}
$cases+=@{name='seven sharpen 1';file=$seven;cells=@{Sharpen=1}}
$cases+=@{name='from the master';master=$true;cells=@{}}
$cases+=@{name='jpeg neutral';file=$photo;cells=@{}}
$cases+=@{name='jpeg blur 0.05';file=$photo;cells=@{Blur=0.05}}
$cases+=@{name='jpeg blur 0.5';file=$photo;cells=@{Blur=0.5}}
$cases+=@{name='jpeg sharpen 0.3';file=$photo;cells=@{Sharpen=0.3}}
$cases+=@{name='jpeg sharpen 1';file=$photo;cells=@{Sharpen=1}}
$cases+=@{name='jpeg denoise 0.5';file=$photo;cells=@{Denoise=0.5}}
$cases+=@{name='jpeg all three';file=$photo;cells=@{Denoise=1;Blur=0.3;Sharpen=1}}

$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
$columns=6
try {
 $app.AlertResponse=7
 $app.EventsEnabled=0
 $document=$app.Documents.Add('')
 $document.Creator=''; $document.Company=''
 $page=$document.Pages.Item(1)
 $rows=[int][math]::Ceiling($cases.Count/$columns)
 # Every picture pixel is a tenth of an inch (a fifth in a small one), each picture has a cell of
 # 5 by 5 inches.
 $pageWidth=$columns*5; $pageHeight=$rows*5
 $page.PageSheet.CellsU('PageWidth').FormulaU="$pageWidth in"
 $page.PageSheet.CellsU('PageHeight').FormulaU="$pageHeight in"
 $frame=$page.DrawRectangle(0,0,$pageWidth,$pageHeight)
 $frame.CellsU('FillForegnd').FormulaU='RGB(255,255,255)'
 $frame.CellsU('LinePattern').FormulaU='0'
 $index=0
 foreach($case in $cases) {
  $file=if($case.file){$case.file}else{$noise}
  $across,$down=if($sizes[$file]){$sizes[$file]}else{$width,$height}
  $shape=$page.Import($file)
  $shape.CellsU('LockAspect').FormulaU='0'
  # Small ones are twice as large: Visio rounds the size of their export.
  $inch=if($sizes[$file]){5}else{10}
  $shape.CellsU('Width').FormulaU="$($across/$inch) in"; $shape.CellsU('Height').FormulaU="$($down/$inch) in"
  if($case.master) {
   $shape.CellsU('Blur').FormulaU='0.5'
   $master=$document.Masters.Drop($shape,0,0)
   $shape.Delete()
   $shape=$page.Drop($master,1,1)
  }
  $shape.Name=$case.name
  $left=0.5+($index%$columns)*5; $top=$pageHeight-0.5-[math]::Floor($index/$columns)*5
  $shape.CellsU('PinX').FormulaU="$($left+$across/$inch/2) in"; $shape.CellsU('PinY').FormulaU="$($top-$down/$inch/2) in"
  foreach($cell in @($case.cells.Keys)) { $shape.CellsU($cell).FormulaU=[string]$case.cells[$cell] }
  $index++
 }
 # An export places a picture up to two of its own pixels off and resamples it, so each picture is
 # exported alone with 100 or 200 pixels for one of its own, and the middle one of them is taken.
 $app.Settings.SetRasterExportResolution(3,1000,1000,0)
 $large=Join-Path $directory 'large.png'
 $picked=[Drawing.Bitmap]::new($columns*50,$rows*50,[Drawing.Imaging.PixelFormat]::Format24bppRgb)
 for($index=0;$index -lt $cases.Count;$index++) {
  $page.Shapes.Item($cases[$index].name).Export($large)
  $image=[Drawing.Bitmap]::new($large)
  try {
   if($index -eq 0) { Write-Output "export $($image.Width) x $($image.Height)" }
   $file=$cases[$index].file
   $across,$down=if($file -and $sizes[$file]){$sizes[$file]}else{$width,$height}
   foreach($y in 0..($down-1)) { foreach($x in 0..($across-1)) {
    $picked.SetPixel(50*($index%$columns)+5+$x,50*[math]::Floor($index/$columns)+5+$y,$image.GetPixel([int][math]::Floor(($x+0.5)*$image.Width/$across),[int][math]::Floor(($y+0.5)*$image.Height/$down)))
   } }
  } finally { $image.Dispose() }
 }
 $picked.Save((Join-Path $directory 'picture-filters.png'),[Drawing.Imaging.ImageFormat]::Png); $picked.Dispose()
 Remove-Item -LiteralPath $large
 $document.SaveAs((Join-Path $directory 'picture-filters.vsdx')) | Out-Null
 [ordered]@{application='Microsoft Visio';version=$app.Version;columns=$columns;cases=@($cases | ForEach-Object { [ordered]@{name=$_.name;size=$(if($_.file -and $sizes[$_.file]){$sizes[$_.file]}else{@($width,$height)})} })} | ConvertTo-Json -Depth 8 -Compress | Set-Content (Join-Path $directory 'evidence.json') -Encoding utf8
} finally { if($document){$document.Saved=$true;$document.Close()};$app.Quit() }
Write-Output $directory
