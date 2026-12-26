param([string]$OutputDirectory = (Join-Path $env:TEMP ('visio-picture-clipping-' + [guid]::NewGuid().ToString('N'))))
# How Visio clips a picture to its ClippingPath cell. Owned native Visio PNG oracle over generated pictures.
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
$directory=[IO.Path]::GetFullPath($OutputDirectory)
if ((Test-Path -LiteralPath $directory) -and @(Get-ChildItem -LiteralPath $directory).Count) { throw 'Use a fresh output directory to avoid native overwrite dialogs.' }
if(-not (Test-Path -LiteralPath $directory)){New-Item -ItemType Directory -Path $directory | Out-Null}
# Four quadrants show the crop, the flips and the rotation at a glance.
$colors=@(@(220,40,40),@(40,160,60),@(40,80,220),@(240,190,30))
$raster=Join-Path $directory 'quadrants.png'
$bitmap=[Drawing.Bitmap]::new(40,30)
foreach($x in 0..39) { foreach($y in 0..29) {
 $color=$colors[[math]::Floor($x/20)+2*[math]::Floor($y/15)]
 $bitmap.SetPixel($x,$y,[Drawing.Color]::FromArgb($color[0],$color[1],$color[2]))
} }
$bitmap.Save($raster); $bitmap.Dispose()
# The same picture as an enhanced metafile of four plain rectangles, 400 by 300 pixels of 0.25 mm.
$vector=Join-Path $directory 'quadrants.emf'
$stream=[IO.MemoryStream]::new(); $writer=[IO.BinaryWriter]::new($stream)
function Add-Record([int]$type,[object[]]$values) {
 $writer.Write($type); $writer.Write([int](8+4*$values.Count)); foreach($value in $values) { $writer.Write([BitConverter]::ToInt32([BitConverter]::GetBytes([uint32]$value),0)) }
}
$records=4*5+3
$bytes=88+12+4*(24+12+24+12+12)+20
Add-Record 1 @(0,0,400,300,0,0,10000,7500,0x464D4520,0x10000,$bytes,$records,2,0,0,0,1000,1000,250,250)
Add-Record 37 @([uint32]2147483656)
foreach($index in 0..3) {
 $color=$colors[$index]; $x=($index%2)*200; $y=[math]::Floor($index/2)*150
 Add-Record 39 @(1,0,($color[0]+256*$color[1]+65536*$color[2]),0)
 Add-Record 37 @(1)
 Add-Record 43 @($x,$y,($x+201),($y+151))
 Add-Record 37 @([uint32]2147483653)
 Add-Record 40 @(1)
}
Add-Record 14 @(0,16,20)
$writer.Flush(); [IO.File]::WriteAllBytes($vector,$stream.ToArray())

$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
# Rows of a Geometry section: a row tag and the formulas of its cells.
$ellipse=@(,@(143,'Width*0.5','Height*0.5','Width','Height*0.5','Width*0.5','Height'))
$triangle=@(@(138,'0','0'),@(139,'Width','0'),@(139,'Width*0.5','Height'),@(139,'0','0'))
$open=@(@(138,'0','0'),@(139,'Width','0'),@(139,'Width*0.5','Height'))
$ring=@(@(138,'0','0'),@(139,'Width','0'),@(139,'Width','Height'),@(139,'0','Height'),@(139,'0','0'),@(138,'Width*0.3','Height*0.3'),@(139,'Width*0.7','Height*0.3'),@(139,'Width*0.7','Height*0.7'),@(139,'Width*0.3','Height*0.7'),@(139,'Width*0.3','Height*0.3'))
$beyond=@(@(138,'-Width*0.2','Height*0.5'),@(139,'Width*0.5','-Height*0.2'),@(139,'Width*1.2','Height*0.5'),@(139,'Width*0.5','Height*1.2'),@(139,'-Width*0.2','Height*0.5'))
$arc=@(@(138,'0','0'),@(139,'Width','0'),@(144,'0','0','Width*0.5','Height','0','1'))
function Set-Rows($shape,$section,$rows) {
 if($shape.SectionExists($section,0)) { $shape.DeleteSection($section) }
 $shape.AddSection($section) | Out-Null
 $shape.AddRow($section,0,137) | Out-Null
 $number=1
 foreach($row in $rows) {
  $shape.AddRow($section,$number,$row[0]) | Out-Null
  foreach($cell in 1..($row.Length-1)) { $shape.CellsSRC($section,$number,$cell-1).FormulaU=$row[$cell] }
  $number++
 }
}
try {
 $app.AlertResponse=7
 $app.EventsEnabled=0
 $document=$app.Documents.Add('')
 $document.Creator=''; $document.Company=''
 $page=$document.Pages.Item(1)
 $page.PageSheet.CellsU('PageWidth').FormulaU='10 in'
 $page.PageSheet.CellsU('PageHeight').FormulaU='11.2 in'
 $frame=$page.DrawRectangle(0,0,10,11.2)
 $frame.CellsU('FillPattern').FormulaU='0'
 $frame.CellsU('LineColor').FormulaU='RGB(200,200,200)'
 $text='"Geometry1.Path"'
 $cases=@(
  @{name='text-value';rows=$ellipse;path=$text},
  @{name='reference';rows=$ellipse;path='Geometry1.Path'},
  @{name='empty';rows=$ellipse;path='""'},
  @{name='not-available';rows=$ellipse;path='NA()'},
  @{name='other-text';rows=$ellipse;path='"M 0 0 L 1 0 L 1 1 Z"'},
  @{name='missing-section';rows=$ellipse;path='"Geometry3.Path"'},
  @{name='second-section';rows=$triangle;second=$ellipse;path='"Geometry2.Path"'},
  @{name='lower-case';rows=$ellipse;path='"geometry1.path"'},
  @{name='no-show';rows=$ellipse;path=$text;noShow=$true},
  @{name='no-fill';rows=$ellipse;path=$text;noFill=$true},
  @{name='open';rows=$open;path=$text},
  @{name='ring';rows=$ring;path=$text},
  @{name='beyond-frame';rows=$beyond;path=$text;crop=@('-Width*0.5','-Height*0.5','Width*2','Height*2')},
  @{name='arc';rows=$arc;path=$text},
  @{name='rotated';rows=$triangle;path=$text;cells=@{Angle='30 deg'}},
  @{name='flipped-x';rows=$arc;path=$text;cells=@{FlipX='1'}},
  @{name='flipped-y';rows=$triangle;path=$text;cells=@{FlipY='1'}},
  @{name='cropped';rows=$ellipse;path=$text;crop=@('-Width*0.25','-Height*0.75','Width*1.5','Height*2')},
  @{name='transparent';rows=$ellipse;path=$text;cells=@{Transparency='50%'}},
  @{name='small-image';rows=$ellipse;path=$text;crop=@('Width*0.25','Height*0.25','Width*0.5','Height*0.5')},
  @{name='vector';rows=$ellipse;path=$text;vector=$true},
  @{name='vector-rotated';rows=$triangle;path=$text;vector=$true;crop=@('-Width*0.25','0','Width*1.5','Height');cells=@{Angle='30 deg';FlipX='1'}},
  @{name='turned-flipped';rows=$arc;path=$text;crop=@('-Width*0.25','-Height*0.25','Width*1.5','Height*1.5');cells=@{Angle='60 deg';FlipX='1';Transparency='30%'}},
  @{name='outlined';rows=$ellipse;path=$text;cells=@{LinePattern='1';LineWeight='3 pt';LineColor='RGB(0,0,0)'}},
  @{name='rectangle-section';path=$text;crop=@('-Width*0.25','-Height*0.25','Width*1.5','Height*1.5')},
  @{name='rounded';path=$text;cells=@{Rounding='0.25 in'}},
  @{name='rounded-unclipped';path='""';cells=@{Rounding='0.25 in'}},
  @{name='spaced';rows=$ellipse;path='" Geometry1.Path "'},
  @{name='zero-padded';rows=$ellipse;path='"Geometry01.Path"'},
  @{name='no-area';rows=@(,@(138,'0','0'));path=$text},
  @{name='line';rows=@(@(138,'0','0'),@(139,'Width','Height'));path=$text},
  @{name='curves';rows=@(@(138,'0','0'),@(236,'Width','0','Width*0.2','Height*0.9','Width*0.8','Height*0.9'));path=$text},
  @{name='two-names';rows=$triangle;second=$ellipse;path='"Geometry1.Path;Geometry2.Path"'},
  @{name='zero';rows=$ellipse;path='"Geometry0.Path"'},
  @{name='overlapping';rows=@(@(138,'0','0'),@(139,'Width*0.7','0'),@(139,'Width*0.7','Height*0.7'),@(139,'0','Height*0.7'),@(139,'0','0'),@(138,'Width*0.3','Height*0.3'),@(139,'Width','Height*0.3'),@(139,'Width','Height'),@(139,'Width*0.3','Height'),@(139,'Width*0.3','Height*0.3'));path=$text}
 )
 $record=@()
 $index=0
 foreach($case in $cases) {
  $x=1+($index%5)*2; $y=10.4-[math]::Floor($index/5)*1.6
  $shape=$page.Import($(if($case.vector){$vector}else{$raster}))
  $shape.Name=$case.name
  $shape.CellsU('LockAspect').FormulaU='0'
  $shape.CellsU('Width').FormulaU='1.2 in'; $shape.CellsU('Height').FormulaU='0.9 in'
  $shape.CellsU('PinX').FormulaU="$x in"; $shape.CellsU('PinY').FormulaU="$y in"
  if($case.second) { $shape.AddSection(11) | Out-Null }
  if($case.rows) { Set-Rows $shape 10 $case.rows }
  if($case.second) { Set-Rows $shape 11 $case.second }
  if($case.noShow) { $shape.CellsSRC(10,0,2).FormulaU='1' }
  if($case.noFill) { $shape.CellsSRC(10,0,0).FormulaU='1' }
  if($case.crop) {
   $names=@('ImgOffsetX','ImgOffsetY','ImgWidth','ImgHeight')
   foreach($part in 0..3) { $shape.CellsU($names[$part]).FormulaForceU=$case.crop[$part] }
  }
  foreach($cell in @($case.cells.Keys)) { if($cell) { $shape.CellsU($cell).FormulaForceU=$case.cells[$cell] } }
  $refused=$null
  try { $shape.CellsU('ClippingPath').FormulaU=$case.path } catch { $refused=$_.Exception.Message.Trim() }
  $record += [ordered]@{name=$case.name;shapeId=[string]$shape.ID;x=$x;y=[math]::Round($y,3);requested=$case.path;formula=$shape.CellsU('ClippingPath').FormulaU;value=$shape.CellsU('ClippingPath').ResultStr('');refused=$refused}
  $index++
 }
 $settings=$app.Settings
 $settings.SetRasterExportResolution(3,200,200,0)
 $page.Export((Join-Path $directory 'picture-clipping.png'))
 # Whether the picture reaches the top left corner of its frame: a clip to an ellipse cuts it off.
 $image=[Drawing.Bitmap]::new((Join-Path $directory 'picture-clipping.png'))
 try {
  foreach($entry in $record) {
   $pixel=$image.GetPixel([int](($entry.x-0.57)/10*$image.Width),[int]((11.2-$entry.y-0.42)/11.2*$image.Height))
   $entry.cornerPainted=($pixel.R -lt 250 -or $pixel.G -lt 250 -or $pixel.B -lt 250)
  }
 } finally { $image.Dispose() }
 $document.SaveAs((Join-Path $directory 'picture-clipping.vsdx')) | Out-Null
 [ordered]@{application='Microsoft Visio';version=$app.Version;cases=$record} | ConvertTo-Json -Depth 8 | Set-Content (Join-Path $directory 'evidence.json') -Encoding utf8
} finally { if($document){$document.Saved=$true;$document.Close()};$app.Quit() }
Write-Output $directory
