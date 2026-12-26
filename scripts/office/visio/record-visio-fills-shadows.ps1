param([string]$OutputDirectory=(Join-Path $env:TEMP ('visio-fills-shadows-'+[guid]::NewGuid().ToString('N'))))
# Records which fills, lines and shadows Visio paints, by sampling its own PNG export of a drawing
# that this script makes. Three pages:
#   gradient  FillPattern or LinePattern against the gradient switch, with and without saved stops
#   show      ShapeShdwShow 0, 1 and 2 on a shape, a group and a group member
#   opacity   a fill that is opaque, half transparent or fully transparent, with and without a line
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'visio-native-gradient.ps1')
Add-Type -AssemblyName System.Drawing
$directory=[IO.Path]::GetFullPath($OutputDirectory)
if(Test-Path -LiteralPath $directory){throw 'Use a fresh output directory.'}
New-Item -ItemType Directory -Path $directory | Out-Null
$inch=[cultureinfo]::InvariantCulture
function Set-Cells($shape,[Collections.IDictionary]$cells){foreach($key in $cells.Keys){$shape.CellsU($key).FormulaForceU=[string]$cells[$key]}}
$plain=[ordered]@{FillPattern=1;FillForegnd='RGB(255,255,0)';FillForegndTrans='0%';FillGradientEnabled=0;LinePattern=0;LineColor='RGB(0,0,255)';LineWeight='0.1 in';LineGradientEnabled=0;Rounding='0 in';ShdwPattern=0}
$shadow=[ordered]@{ShdwPattern=1;ShdwForegnd='RGB(255,0,0)';ShdwForegndTrans='0%';ShapeShdwType=1;ShapeShdwOffsetX='0.25 in';ShapeShdwOffsetY='-0.25 in';ShapeShdwScaleFactor='100%';ShapeShdwBlur='0 pt';ShapeShdwShow=0}
$memberShadow=[ordered]@{};foreach($key in $shadow.Keys){$memberShadow[$key]=$shadow[$key]};$memberShadow.ShdwForegnd='RGB(0,160,0)'
$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
try {
 $app.AlertResponse=7
 $document=$app.Documents.Add('')
 $script:cases=@()
 function New-Case([string]$name,$page,[int]$index,[hashtable]$points){
  $x=0.5+2*($index % 8);$y=0.5+2*[Math]::Floor($index/8)
  $script:cases+=,[ordered]@{name=$name;page=$page.NameU;x=$x;y=$y;points=$points}
  return @($x,$y)
 }
 function New-Box($page,[double]$x,[double]$y,[double]$w=1,[double]$h=1,[Collections.IDictionary]$cells=@{}){
  $shape=$page.DrawRectangle($x,$y,$x+$w,$y+$h);Set-Cells $shape $plain;Set-Cells $shape $cells;return $shape
 }
 # Corner marks pin the exported area to the whole page.
 function New-Page([string]$name,[int]$rows){
  $page=if($document.Pages.Count -eq 1 -and $document.Pages.Item(1).Shapes.Count -eq 0){$document.Pages.Item(1)}else{$document.Pages.Add()}
  $page.Name=$name
  $page.PageSheet.CellsU('PageWidth').ResultIU=16;$page.PageSheet.CellsU('PageHeight').ResultIU=2*$rows
  New-Box $page 0 0 0.02 0.02 @{FillForegnd='RGB(0,0,0)'} | Out-Null
  New-Box $page 15.98 (2*$rows-0.02) 0.02 0.02 @{FillForegnd='RGB(0,0,0)'} | Out-Null
  return $page
 }
 $inside=@{left=@(0.15,0.5);middle=@(0.5,0.5);right=@(0.85,0.5)}
 $edge=@{lineLeft=@(0.2,0);lineRight=@(0.8,0);middle=@(0.5,0.5)}
 $page=New-Page 'gradient' 5;$index=0
 # A cyan backdrop tells a white fill from none.
 New-Box $page 0.25 0.25 15.5 9.5 @{FillForegnd='RGB(0,255,255)'} | Out-Null
 foreach($paint in 'Fill','Line'){foreach($stops in 'saved','one','none'){foreach($enabled in 0,1){foreach($pattern in 0,1,5){
  $points=if($paint -eq 'Fill'){$inside}else{$edge}
  $at=New-Case "$paint pattern $pattern gradient $enabled stops $stops" $page $index $points;$index++
  $cells=@{};if($paint -eq 'Line'){$cells.FillPattern=0}
  $cells["${paint}Pattern"]=$pattern
  $shape=New-Box $page $at[0] $at[1] 1 1 $cells
  if($stops -eq 'saved'){Set-VisioNativeGradient $shape $paint '0 deg' 'RGB(255,0,0)' 'RGB(0,0,255)' '0%' '0%'}
  if($stops -eq 'one'){
   $section=if($paint -eq 'Line'){248}else{249}
   if(!$shape.SectionExists($section,1)){$shape.AddSection($section)|Out-Null}
   while($shape.RowCount($section) -lt 1){$shape.AddRow($section,-1,0)|Out-Null}
   $shape.CellsSRC($section,0,0).FormulaU='RGB(255,0,0)';$shape.CellsSRC($section,0,1).FormulaU='0%';$shape.CellsSRC($section,0,2).FormulaU='0%'
  }
  $shape.CellsU("${paint}GradientEnabled").FormulaU=[string]$enabled
 }}}}
 # A shadow falls to the lower right: "beside" is seen only when there is one.
 $page=New-Page 'show' 9;$index=0
 foreach($show in 0,1,2){
  $at=New-Case "shape show $show" $page $index @{beside=@(1.12,0.5);fill=@(0.5,0.5)};$index++
  $cells=[ordered]@{};foreach($key in $shadow.Keys){$cells[$key]=$shadow[$key]};$cells.ShapeShdwShow=$show
  New-Box $page $at[0] $at[1] 1 1 $cells | Out-Null
 }
 # A group draws the box on the left itself; its member is the box on the right. Their shadows have
 # different colours. "again" is where a shadow of the member's shadow would fall. A nested group
 # sits in one more group, which has no shadow of its own.
 function Add-GroupOutline($group){
  $group.AddSection(10)|Out-Null;$group.AddRow(10,0,137)|Out-Null
  $corner=@(@(0,0),@(0.4,0),@(0.4,0.4),@(0,0.4),@(0,0))
  for($i=0;$i -lt 5;$i++){
   $row=$group.AddRow(10,$i+1,$(if($i){139}else{138}))
   $group.CellsSRC(10,$row,0).FormulaU=$corner[$i][0].ToString($inch)+' in'
   $group.CellsSRC(10,$row,1).FormulaU=$corner[$i][1].ToString($inch)+' in'
  }
  $group.CellsU('Geometry1.NoFill').FormulaU='0'
 }
 function New-Group($page,$shapes){
  $selection=$page.CreateSelection(0)
  foreach($shape in $shapes){$selection.Select($shape,2)}
  return $selection.Group()
 }
 foreach($nested in 0,1){foreach($groupShadow in 1,0){foreach($memberPattern in 1,0){foreach($show in 0,1,2){foreach($memberShow in 0,1,2){
  if(!$groupShadow -and ($nested -or !$memberPattern)){continue}
  $at=New-Case "nested $nested group shadow $groupShadow show $show member shadow $memberPattern show $memberShow" $page $index @{group=@(0.3,-0.12);member=@(1.1,-0.12);again=@(1.35,-0.37)};$index++
  $member=New-Box $page ($at[0]+0.8) $at[1] 0.4 0.4
  $second=New-Box $page $at[0] $at[1] 0.4 0.4
  $group=New-Group $page @($member,$second)
  Set-Cells $group $plain;Set-Cells $group $shadow
  $group.CellsU('ShdwPattern').FormulaForceU=[string]$groupShadow;$group.CellsU('ShapeShdwShow').FormulaForceU=[string]$show
  foreach($child in @($group.Shapes)){
   Set-Cells $child $plain;Set-Cells $child $memberShadow
   $child.CellsU('ShdwPattern').FormulaForceU=[string]$memberPattern;$child.CellsU('ShapeShdwShow').FormulaForceU=[string]$memberShow
   if($child.CellsU('PinX').ResultIU -lt 0.5){Set-Cells $child @{FillPattern=0;ShdwPattern=0}}
  }
  Add-GroupOutline $group
  if($nested){
   $other=New-Box $page $at[0] ($at[1]+0.6) 0.4 0.4
   New-Group $page @($group,$other)|Out-Null
  }
 }}}}}
 $page=New-Page 'opacity' 5;$index=0
 # Only a shadow of type 0 reads the page's own offset.
 Set-Cells $page.PageSheet @{ShdwOffsetX='0.4 in';ShdwOffsetY='-0.3 in'}
 foreach($fill in 'none','0%','50%','99%','100%'){foreach($line in 0,1){foreach($transparency in '0%','50%'){
  $at=New-Case "fill $fill line $line shadow $transparency" $page $index @{beside=@(1.12,0.4);under=@(0.5,0.5);underLine=@(0.5,-0.25);lineShadow=@(1.25,0.4);clear=@(0.1,0.9)};$index++
  $cells=[ordered]@{};foreach($key in $shadow.Keys){$cells[$key]=$shadow[$key]};$cells.ShdwForegndTrans=$transparency
  if($fill -eq 'none'){$cells.FillPattern=0}else{$cells.FillForegndTrans=$fill}
  $cells.LinePattern=$line
  New-Box $page $at[0] $at[1] 1 1 $cells | Out-Null
 }}}
 # Stops from opaque to clear, a clear line, and text with nothing painted behind it.
 $at=New-Case 'gradient to clear' $page $index @{left=@(0.4,-0.12);middle=@(0.75,-0.12);right=@(1.12,-0.12)};$index++
 $shape=New-Box $page $at[0] $at[1] 1 1 $shadow
 Set-VisioNativeGradient $shape 'Fill' '0 deg' 'RGB(255,255,0)' 'RGB(255,255,0)' '0%' '100%'
 $shape.CellsU('ShapeShdwOffsetX').FormulaU='0.25 in'
 foreach($transparency in '50%','99%','100%'){
  $at=New-Case "line clear $transparency" $page $index @{beside=@(1.12,0.4);lineShadow=@(1.25,0.4)};$index++
  $shape=New-Box $page $at[0] $at[1] 1 1 $shadow
  Set-Cells $shape @{FillPattern=0;LinePattern=1;LineColorTrans=$transparency}
 }
 # The entirely clear line again, over each kind of fill and with a blurred shadow.
 foreach($blur in '0 pt','4 pt'){foreach($fill in 'none','0%','50%','100%'){
  if($blur -eq '0 pt' -and $fill -eq 'none'){continue}
  $at=New-Case "line clear 100% fill $fill blur $blur" $page $index @{beside=@(1.12,0.4);lineShadow=@(1.29,0.4)};$index++
  $shape=New-Box $page $at[0] $at[1] 1 1 $shadow
  if($fill -eq 'none'){Set-Cells $shape @{FillPattern=0}}else{Set-Cells $shape @{FillForegndTrans=$fill}}
  Set-Cells $shape @{LinePattern=1;LineColorTrans='100%';LineWeight='0.2 in';ShapeShdwBlur=$blur}
 }}
 $at=New-Case 'page shadow' $page $index @{own=@(0.1,-0.22);page=@(1.35,-0.2)};$index++
 New-Box $page $at[0] $at[1] 1 1 $shadow | ForEach-Object {Set-Cells $_ @{ShapeShdwType=0;ShapeShdwBlur='4 pt'}}
 foreach($fill in 'none','0%','100%'){foreach($line in 0,1){
  $at=New-Case "text fill $fill line $line" $page $index @{textShadow=@(0.75,0.25)};$index++
  $shape=New-Box $page $at[0] $at[1] 1 1 $shadow
  if($fill -eq 'none'){Set-Cells $shape @{FillPattern=0}}else{Set-Cells $shape @{FillForegndTrans=$fill}}
  Set-Cells $shape @{LinePattern=$line}
  # A solid block, so that a sample does not depend on a letter's shape.
  $shape.Text=[string][char]0x2588;Set-Cells $shape @{'Char.Size'='40 pt'}
 }}
 $results=@()
 foreach($page in $document.Pages){
  $file=Join-Path $directory ($page.NameU+'.png');$page.Export($file)
  $bitmap=[Drawing.Bitmap]::FromFile($file)
  try {
   $scale=$bitmap.Width/16.0;$height=$page.PageSheet.CellsU('PageHeight').ResultIU
   foreach($case in $script:cases | Where-Object {$_.page -eq $page.NameU}){
    $colors=[ordered]@{}
    foreach($key in $case.points.Keys | Sort-Object){
     $point=$case.points[$key]
     $color=$bitmap.GetPixel([int](($case.x+$point[0])*$scale),[int](($height-$case.y-$point[1])*$scale))
     $colors[$key]='#{0:x2}{1:x2}{2:x2}' -f $color.R,$color.G,$color.B
    }
    $results+=,[ordered]@{page=$case.page;name=$case.name;colors=$colors}
   }
  } finally {$bitmap.Dispose()}
 }
 $document.SaveAs((Join-Path $directory 'fills-shadows-native.vsdx')) | Out-Null
 [ordered]@{application='Microsoft Visio';version=$app.Version;build=$app.Build;cases=$results} | ConvertTo-Json -Depth 6 | Set-Content (Join-Path $directory 'fills-shadows-native.json') -Encoding utf8
} finally {
 try {if($document){$document.Saved=$true;$document.Close()}} finally {$app.Quit()}
}
Write-Output $directory
