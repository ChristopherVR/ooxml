param([string]$OutputDirectory=(Join-Path $env:TEMP ('visio-layer-paint-'+[guid]::NewGuid().ToString('N'))))
# What Visio paints in the color of a layer, where record-visio-layer-colors.ps1 stops: shapes on
# several layers, a white layer, gradients over a fill pattern, text backgrounds, patterns the drawing
# defines, groups, pictures, effects, line ends, connectors and masters, and every shape of the drawing
# create-visio-theme-drawing.mjs makes. Samples the PNG export of an invisible Visio of its own.
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'visio-native-gradient.ps1')
Add-Type -AssemblyName System.Drawing
$directory=[IO.Path]::GetFullPath($OutputDirectory)
if(Test-Path -LiteralPath $directory){throw 'Use a fresh output directory.'}
New-Item -ItemType Directory -Path $directory | Out-Null
$raster=Join-Path $directory 'picture.png'
$bitmap=[Drawing.Bitmap]::new(20,14);$graphics=[Drawing.Graphics]::FromImage($bitmap);$graphics.Clear([Drawing.Color]::FromArgb(40,80,220));$graphics.Dispose()
$bitmap.Save($raster)
$metafile=Join-Path $directory 'picture.emf'
# Two bands of 100 by 140 pixels in plain GDI records, which the viewer reads as well.
$records=@(,@(37,2147483656))
foreach($band in @(1,0,0xDC5028),@(2,100,0)){$records+=,@(39,$band[0],0,$band[2],0);$records+=,@(37,$band[0]);$records+=,@(43,$band[1],0,($band[1]+100),140)}
$records+=,@(14,0,16,20)
$length=108;foreach($record in $records){$length+=4+4*$record.Count}
$stream=[IO.MemoryStream]::new();$writer=[IO.BinaryWriter]::new($stream)
foreach($word in 1,108,0,0,199,139,0,0,5292,3704,0x464D4520,0x10000,$length,($records.Count+1),3,0,0,0,1000,1000,265,265,0,0,0,264600,264600){$writer.Write([uint32]$word)}
foreach($record in $records){$writer.Write([uint32]$record[0]);$writer.Write([uint32](4+4*$record.Count));foreach($word in $record[1..($record.Count-1)]){$writer.Write([uint32]$word)}}
[IO.File]::WriteAllBytes($metafile,$stream.ToArray());$writer.Dispose()
$bitmap.Dispose()
$themed=Join-Path $directory 'themed.vsdx';$list=Join-Path $directory 'themed.json'
& node (Join-Path $PSScriptRoot 'create-visio-theme-drawing.mjs') $themed $list
if($LASTEXITCODE){throw 'The themed drawing could not be made.'}
$drawing=Get-Content -LiteralPath $list -Raw | ConvertFrom-Json

$pageWidth=12.0;$pageHeight=12.0;$columns=9
$invariant=[cultureinfo]::InvariantCulture
$red='RGB(255,0,0)'
# Name, color and transparency. Row 40 does not exist.
$layers=@(
 @('red',$red,'0%'),@('same',$red,'0%'),@('half',$red,'50%'),@('index','2','0%'),@('index2','2','0%'),@('blue','RGB(0,0,255)','0%'),
 @('plain','255','0%'),@('white','RGB(255,255,255)','0%'),@('white-index','1','0%'),@('near-white','RGB(254,254,254)','0%'),
 @('white-half','RGB(255,255,255)','50%'),@('theme','THEMEVAL("AccentColor2")','0%'),@('black','0','0%')
)
$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
try {
 $app.AlertResponse=7;$app.EventsEnabled=0
 $document=$app.Documents.Add('')
 $document.Creator='';$document.Company=''
 $page=$document.Pages.Item(1);$page.Name='Layers'
 $page.PageSheet.CellsU('PageWidth').ResultIU=$pageWidth;$page.PageSheet.CellsU('PageHeight').ResultIU=$pageHeight
 $rows=@{}
 function Add-Layer([string]$name,[string]$color,[string]$transparency){
  $layer=$page.Layers.Add($name);$layer.CellsC(2).FormulaU=$color;$layer.CellsC(11).FormulaU=$transparency;$rows[$name]=[string]$layer.Row
 }
 foreach($layer in $layers){Add-Layer @layer}
 # The colour the theme layer has, as a plain colour, and a hidden layer.
 Add-Layer 'theme-copy' ($page.Layers.ItemU('theme').CellsC(2).ResultStrU('') -replace ' ','') '0%'
 Add-Layer 'hidden-blue' 'RGB(0,0,255)' '0%';$page.Layers.ItemU('hidden-blue').CellsC(4).FormulaU='0'
 function Set-Cells($shape,[Collections.IDictionary]$cells){foreach($key in $cells.Keys){$shape.CellsU($key).FormulaForceU=[string]$cells[$key]}}
 function Set-Layers($shape,[string]$names){
  $members=@($names -split ',' | Where-Object {$_} | ForEach-Object {if($rows[$_]){$rows[$_]}else{$_}}) -join ';'
  $shape.CellsU('LayerMember').FormulaForceU='"'+$members+'"'
 }
 # A grey backdrop tells white from nothing and pins the export to the page.
 $backdrop=$page.DrawRectangle(0,0,$pageWidth,$pageHeight)
 Set-Cells $backdrop @{FillForegnd='RGB(200,200,200)';LinePattern=0}
 $base=[ordered]@{FillForegnd='RGB(0,255,0)';FillBkgnd='RGB(255,255,0)';FillPattern=1;LineColor='RGB(0,0,255)';LineWeight='0.08 in';ShdwPattern=0;'Char.Color'='RGB(0,160,160)';'Char.Size'='16 pt'}
 $script:cases=@()
 # Points are inches from the lower left corner of the box of a case.
 $points=[ordered]@{line=@(0.3,-0.02);fill=@(0.12,0.35);text=@(0.26,0.35)}
 # Two blocks with a gap: the gap shows the text background.
 $blocks=[string][char]0x2588+[char]0x2003+[char]0x2588
 function New-Case([string]$name,[string]$members,[Collections.IDictionary]$at){
  $index=$script:cases.Count
  $script:x=0.35+1.3*($index % $columns);$script:y=$pageHeight-1.05-1.15*[Math]::Floor($index/$columns)
  $script:cases+=,[ordered]@{name=$name;layers=$members;x=$script:x;y=$script:y;points=$at}
 }
 function Set-Case($shape,[string]$name,[string]$members){
  $shape.Name=$name;Set-Layers $shape $members
  $script:cases[-1].shapeId=[string]$shape.ID
 }
 function New-Box([string]$name,[string]$members,[Collections.IDictionary]$cells=@{},[Collections.IDictionary]$at=$points){
  New-Case $name $members $at
  $shape=$page.DrawRectangle($script:x,$script:y,$script:x+0.9,$script:y+0.7)
  $shape.Text=$blocks;Set-Cells $shape $base;Set-Cells $shape $cells;Set-Case $shape $name $members
  return $shape
 }

 foreach($members in 'red','red,same','red,half','half,red','red,index','index,index2','red,blue','red,plain','red,40','40','red,hidden-blue','theme','theme,theme-copy','index','black'){
  New-Box "on $members" $members | Out-Null
 }
 foreach($members in 'white','white-index','near-white','white-half'){New-Box "on $members" $members | Out-Null}
 # The darkest pixel of an area is the background between the lines of a hatch.
 $hatch=[ordered]@{line=@(0.3,-0.02);fill=@(0.12,0.35,'lightest');hatchBackground=@(0.12,0.35,'darkest');text=@(0.26,0.35)}
 foreach($pattern in 0,8){New-Box "white fill $pattern" 'white' @{FillPattern=$pattern} $(if($pattern){$hatch}else{$points}) | Out-Null}
 foreach($pattern in 0,1,8){
  $shape=New-Box "gradient fill over $pattern" 'red' @{FillPattern=$pattern}
  Set-VisioNativeFillGradient $shape '0 deg' 'RGB(0,255,0)' 'RGB(0,0,255)' '0%' '0%'
 }
 New-Box 'gradient fill without stops' 'red' @{FillPattern=0;FillGradientEnabled=1} | Out-Null
 $shape=New-Box 'gradient line' 'red'
 Set-VisioNativeGradient $shape 'Line' '0 deg' 'RGB(0,255,0)' 'RGB(0,0,255)' '0%' '0%'

 $gap=[ordered]@{line=@(0.3,-0.02);fill=@(0.12,0.35);background=@(0.45,0.35)}
 $yellow='RGB(255,255,0)'
 foreach($case in @('','0%'),@('','50%'),@('red','0%'),@('red','50%'),@('red','99%'),@('red','100%'),@('half','0%'),@('half','50%'),@('white','0%')){
  New-Box "text background $($case[1]) on $($case[0])" $case[0] @{FillPattern=0;TextBkgnd=$yellow;TextBkgndTrans=$case[1]} $gap | Out-Null
 }
 New-Box 'no text background' 'red' @{FillPattern=0;TextBkgnd=0} $gap | Out-Null

 # A pattern with an orange, a black and a white part, repeated from the lower left corner.
 $master=$document.Masters.Add();$master.NameU='parts';$master.PatternFlags=4
 $sheet=$master.Open();Set-Cells $sheet.PageSheet @{PageWidth='2 in';PageHeight='2 in'}
 foreach($part in @(0.7,1.0,'RGB(255,200,0)'),@(0.7,0.8,'0'),@(0.9,1.0,'1')){
  $box=$sheet.DrawRectangle($part[0],0.7,$part[1],1.0);Set-Cells $box @{LinePattern=0;FillForegnd=$part[2]}
 }
 $sheet.CreateSelection(1).Group() | Out-Null;$sheet.Close()
 $parts=[ordered]@{black=@(0.05,0.35);own=@(0.15,0.35);white=@(0.25,0.35)}
 foreach($members in '','red','half','white'){
  $shape=New-Box "defined fill on $members" $members @{LinePattern=0;FillPattern='USE("parts")'} $parts
  $shape.Text=''
 }

 # The box on the left is a member, the rest of the group is its own geometry.
 $grouped=[ordered]@{line=@(0.92,0.35);fill=@(0.7,0.35);member=@(0.2,0.35);memberLine=@(0.57,0.35)}
 foreach($case in @('',''),@('red',''),@('','red'),@('red','blue'),@('red,blue','red')){
  New-Case "group on $($case[0]) member on $($case[1])" $case[0] $grouped
  $left=$page.DrawRectangle($script:x+0.05,$script:y+0.1,$script:x+0.4,$script:y+0.6);$right=$page.DrawRectangle($script:x+0.5,$script:y+0.1,$script:x+0.6,$script:y+0.6)
  $selection=$page.CreateSelection(0);$selection.Select($left,2);$selection.Select($right,2);$group=$selection.Group()
  Set-Cells $group @{Width='0.9 in';Height='0.7 in';PinX=($script:x+0.45).ToString($invariant)+' in';PinY=($script:y+0.35).ToString($invariant)+' in'}
  $group.AddSection(10) | Out-Null;$group.AddRow(10,0,137) | Out-Null
  $corner=@(@('0','0'),@('Width','0'),@('Width','Height'),@('0','Height'),@('0','0'))
  foreach($i in 0..4){
   $row=$group.AddRow(10,$i+1,$(if($i){139}else{138}))
   $group.CellsSRC(10,$row,0).FormulaU=$corner[$i][0];$group.CellsSRC(10,$row,1).FormulaU=$corner[$i][1]
  }
  $group.CellsU('Geometry1.NoFill').FormulaU='0'
  Set-Cells $group $base;Set-Cells $group @{DisplayMode=1}
  $first=$group.Shapes.Item(1);$second=$group.Shapes.Item(2)
  Set-Cells $first $base;Set-Cells $first @{FillForegnd='RGB(255,192,0)'};Set-Cells $second @{FillPattern=0;LinePattern=0}
  Set-Layers $first $case[1];Set-Layers $second ''
  Set-Case $group $script:cases[-1].name $case[0]
 }

 foreach($members in '','red','half'){
  New-Case "picture on $members" $members ([ordered]@{line=@(0.3,-0.02);picture=@(0.45,0.35)})
  $shape=$page.Import($raster)
  Set-Cells $shape @{LockAspect=0;Width='0.9 in';Height='0.7 in';PinX=($script:x+0.45).ToString($invariant)+' in';PinY=($script:y+0.35).ToString($invariant)+' in';LinePattern=1;LineWeight='0.08 in';LineColor='RGB(0,0,255)'}
  Set-Case $shape $script:cases[-1].name $members
 }
 $green='RGB(0,160,0)';$purple='RGB(160,0,160)'
 $shadow=[ordered]@{ShdwPattern=1;ShdwForegnd=$green;ShdwForegndTrans='0%';ShapeShdwType=1;ShapeShdwOffsetX='0.15 in';ShapeShdwOffsetY='-0.15 in';ShapeShdwScaleFactor='100%';ShapeShdwBlur='0 pt'}
 foreach($members in 'red','half'){New-Box "shadow on $members" $members $shadow ([ordered]@{shadow=@(0.97,0.35)}) | Out-Null}
 $clear=[ordered]@{FillForegndTrans='50%';LineColorTrans='50%'};foreach($key in $shadow.Keys){$clear[$key]=$shadow[$key]}
 New-Box 'shadow of a half clear shape on ' '' $clear ([ordered]@{shadow=@(0.97,0.35)}) | Out-Null
 New-Box 'glow on red' 'red' @{GlowSize='14 pt';GlowColor=$green;GlowColorTrans='0%'} ([ordered]@{glow=@(0.45,-0.07)}) | Out-Null
 New-Box 'solid on red' 'red' @{BevelTopType=5;BevelTopWidth='0 pt';BevelTopHeight='0 pt';BevelDepthSize='30 pt';BevelDepthColor=$green;BevelContourSize='6 pt';BevelContourColor=$purple;RotationXAngle='40 deg'} ([ordered]@{contour=@(0.45,-0.07);fill=@(0.2,0.35);side=@(0.9,0.35)}) | Out-Null
 New-Box 'reflection on red' 'red' @{ReflectionSize='50%';ReflectionTrans='0%';ReflectionDist='0 pt';ReflectionBlur='0 pt'} ([ordered]@{line=@(0.3,0.68);fill=@(0.12,0.35);reflected=@(0.12,-0.08);reflectedText=@(0.26,-0.3)}) | Out-Null
 New-Box 'bevel on red' 'red' @{BevelTopType=5;BevelTopWidth='6 pt';BevelTopHeight='6 pt';BevelLightingType=0} ([ordered]@{fill=@(0.17,0.35)}) | Out-Null

 foreach($members in '','red'){
  New-Case "arrows on $members" $members ([ordered]@{line=@(0.45,0.35);start=@(0.1,0.35);end=@(0.8,0.35)})
  $shape=$page.DrawLine($script:x,$script:y+0.35,$script:x+0.9,$script:y+0.35)
  Set-Cells $shape @{LineColor='RGB(0,0,255)';LineWeight='0.08 in';BeginArrow=11;EndArrow=4;BeginArrowSize=2;EndArrowSize=2}
  Set-Case $shape $script:cases[-1].name $members
 }
 New-Case 'connector on red' 'red' ([ordered]@{line=@(0.45,0.17)})
 $shape=$page.Drop($app.ConnectorToolDataObject,$script:x+0.45,$script:y+0.35)
 Set-Cells $shape @{BeginX=$script:x.ToString($invariant)+' in';EndX=($script:x+0.9).ToString($invariant)+' in';BeginY=($script:y+0.35).ToString($invariant)+' in';EndY=($script:y+0.35).ToString($invariant)+' in';LineColor='RGB(0,0,255)';LineWeight='0.08 in'}
 Set-Case $shape 'connector on red' 'red'
 # An instance of a master put on a layer, and one whose master brings its own layer.
 foreach($own in $false,$true){
  $master=$document.Masters.Add();$master.NameU=$(if($own){'layered'}else{'box'})
  $sheet=$master.Open();$box=$sheet.DrawRectangle(0,0,0.9,0.7);$box.Text=$blocks;Set-Cells $box $base
  if($own){$layer=$sheet.Layers.Add('purple');$layer.CellsC(2).FormulaU=$purple;$layer.Add($box,0)}
  $sheet.Close()
  $name=$(if($own){'master with a layer'}else{'instance on red'})
  New-Case $name $(if($own){'purple'}else{'red'}) $points
  $shape=$page.Drop($master,$script:x+0.45,$script:y+0.35)
  $shape.Name=$name;$script:cases[-1].shapeId=[string]$shape.ID
  if(-not $own){Set-Layers $shape 'red'}
  if($own){$sheet=$master.Open();$masterFile=Join-Path $directory 'master.png';$sheet.Export($masterFile);$sheet.Close()}
 }
 # A pattern whose master is missing, a gradient over a pattern of the drawing, and a metafile.
 foreach($gradient in $false,$true){
  foreach($members in '','red','half','white'){
   $shape=New-Box "missing pattern$(if($gradient){' under a gradient'}) on $members" $members @{FillPattern='USE("nope")'}
   if($gradient){Set-VisioNativeFillGradient $shape '0 deg' 'RGB(0,255,0)' 'RGB(0,0,255)' '0%' '0%'}
  }
 }
 foreach($members in '','red','half','white'){
  $shape=New-Box "defined fill under a gradient on $members" $members @{LinePattern=0;FillPattern='USE("parts")'} $parts
  Set-VisioNativeFillGradient $shape '0 deg' 'RGB(0,255,0)' 'RGB(0,0,255)' '0%' '0%'
  $shape.Text=''
 }
 foreach($members in '','red','half'){
  New-Case "metafile on $members" $members ([ordered]@{line=@(0.3,-0.02);blue=@(0.2,0.35);black=@(0.7,0.35)})
  $shape=$page.Import($metafile)
  Set-Cells $shape @{LockAspect=0;Width='0.9 in';Height='0.7 in';PinX=($script:x+0.45).ToString($invariant)+' in';PinY=($script:y+0.35).ToString($invariant)+' in';LinePattern=1;LineWeight='0.08 in';LineColor='RGB(0,0,255)'}
  Set-Case $shape $script:cases[-1].name $members
 }

 $app.Settings.SetRasterExportResolution(3,150,150,0)
 function Read-Points([string]$file,[double]$height,[double]$width,$entries){
  $bitmap=[Drawing.Bitmap]::FromFile($file)
  try {
   $scale=$bitmap.Width/$width
   foreach($entry in $entries){
    $colors=[ordered]@{}
    foreach($key in $entry.points.Keys){
     $at=$entry.points[$key]
     $left=[int](($entry.x+$at[0])*$scale);$top=[int](($height-$entry.y-$at[1])*$scale)
     $color=$bitmap.GetPixel($left,$top)
     if($at.Count -gt 2){
      $area=foreach($dx in -4..4){foreach($dy in -8..8){$bitmap.GetPixel($left+$dx,$top+$dy)}}
      $color=$area | Sort-Object {$_.R+$_.G+$_.B} -Descending:($at[2] -eq 'lightest') | Select-Object -First 1
     }
     $colors[$key]='#{0:x2}{1:x2}{2:x2}' -f $color.R,$color.G,$color.B
    }
    $colors
   }
  } finally {$bitmap.Dispose()}
 }
 $file=Join-Path $directory 'layer-paint-visio.png';$page.Export($file)
 $colors=@(Read-Points $file $pageHeight $pageWidth $script:cases)
 $results=@(foreach($i in 0..($script:cases.Count-1)){[ordered]@{name=$script:cases[$i].name;shapeId=$script:cases[$i].shapeId;colors=$colors[$i]}})
 # The export of a master is as large as its shape with its line, 0.98 by 0.78 inches.
 $masterColors=@(Read-Points $masterFile 0.78 0.98 @(@{x=0.04;y=0.04;points=$points}))[0]
 $document.SaveAs((Join-Path $directory 'layer-paint-native.vsdx')) | Out-Null
 $document.Saved=$true;$document.Close();$document=$null

 # The themed drawing with every shape, members too, on one red layer. Only the fill is sampled.
 $document=$app.Documents.OpenEx($themed,0x82)
 function Set-AllLayers($shape,[string]$row){foreach($child in @($shape.Shapes)){Set-AllLayers $child $row};$shape.CellsU('LayerMember').FormulaForceU='"'+$row+'"'}
 $fills=[ordered]@{}
 foreach($number in 1,2){
  $page=$document.Pages.Item($number);$layer=$page.Layers.Add('red');$layer.CellsC(2).FormulaU=$red
  foreach($shape in @($page.Shapes)){Set-AllLayers $shape ([string]$layer.Row)}
  $file=Join-Path $directory "themed-$number.png";$page.Export($file)
  $entries=@($drawing.cases | Where-Object page -eq $number | ForEach-Object {@{name=$_.name;x=$_.x;y=$_.y;points=@{fill=@(0.3,0.72)}}})
  $sampled=@(Read-Points $file $drawing.heights[$number-1] $drawing.width $entries)
  foreach($i in 0..($entries.Count-1)){$fills[$entries[$i].name]=$sampled[$i].fill}
 }
 [ordered]@{application='Microsoft Visio';version=$app.Version;build=$app.Build;cases=$results;layeredMaster=$masterColors;themedFills=$fills} | ConvertTo-Json -Depth 6 | Set-Content (Join-Path $directory 'layer-paint-native.json') -Encoding utf8
} finally {
 try {if($document){$document.Saved=$true;$document.Close()}} finally {$app.Quit()}
}
Write-Output $directory
