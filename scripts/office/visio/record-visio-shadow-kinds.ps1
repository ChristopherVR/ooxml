param([string]$OutputDirectory=(Join-Path $env:TEMP ('visio-shadow-kinds-'+[guid]::NewGuid().ToString('N'))))
# Records the shadows Visio paints for a drawing that this script makes, by measuring its own PNG
# export (96 pixels an inch). Every shadow is red. Two pages:
#   outer  scaled, slanted and blurred shadows, and those of texts, pictures, arrowheads and groups,
#          each moved clear of what casts it: the box of what is red, and how far a blur reaches
#   inner  shadows on the shape itself: how much of one row and one column is red
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies System.Drawing @'
using System;using System.Drawing;
public static class ShadowPixels {
 // How red a pixel over white is, or over the yellow of a shape.
 static double Red(Color c){return c.R<200?0:(255-Math.Max(c.G,c.B))/255.0;}
 static double OnShape(Color c){return c.R<200?0:1-c.G/255.0;}
 public static double[] Box(Bitmap b,int x,int y,int wide,int high){
  int l=int.MaxValue,t=int.MaxValue,r=-1,d=-1;double most=0;
  for(int j=y;j<Math.Min(y+high,b.Height);j++)for(int i=x;i<Math.Min(x+wide,b.Width);i++){var red=Red(b.GetPixel(i,j));
   if(b.GetPixel(i,j).B>b.GetPixel(i,j).G+40)continue;
   most=Math.Max(most,red);if(red<0.4)continue;l=Math.Min(l,i);t=Math.Min(t,j);r=Math.Max(r,i+1);d=Math.Max(d,j+1);}
  return new[]{l,t,r,d,most};
 }
 // The distance in which an edge rises from 16% to 84%: twice the deviation of a Gaussian blur.
 public static double Rise(Bitmap b,int from,int to,int y){
  double a=double.NaN,z=double.NaN,last=0;
  for(int i=from;i<to;i++){var red=Red(b.GetPixel(i,y));
   if(double.IsNaN(a)&&red>=0.1587)a=i-(red-0.1587)/(red-last);
   if(double.IsNaN(z)&&red>=0.8413)z=i-(red-0.8413)/(red-last);last=red;}
  return z-a;
 }
 public static double Along(Bitmap b,int x,int y,int dx,int dy,int count){
  double sum=0;for(int i=0;i<count;i++)sum+=OnShape(b.GetPixel(x+i*dx,y+i*dy));return sum/count;
 }
}
'@
$directory=[IO.Path]::GetFullPath($OutputDirectory)
if(Test-Path -LiteralPath $directory){throw 'Use a fresh output directory.'}
New-Item -ItemType Directory -Path $directory | Out-Null
function Set-Cells($shape,[Collections.IDictionary]$cells){foreach($key in $cells.Keys){$shape.CellsU($key).FormulaForceU=[string]$cells[$key]}}
$plain=[ordered]@{FillPattern=1;FillForegnd='RGB(255,255,0)';FillForegndTrans='0%';FillGradientEnabled=0;LinePattern=0;LineColor='RGB(0,0,255)';LineWeight='0.1 in';LineGradientEnabled=0;Rounding='0 in';ShdwPattern=0}
$shadow=[ordered]@{ShdwPattern=1;ShdwForegnd='RGB(255,0,0)';ShdwForegndTrans='0%';ShapeShdwType=1;ShapeShdwOffsetX='2 in';ShapeShdwOffsetY='0 in';ShapeShdwScaleFactor='100%';ShapeShdwBlur='0 pt';ShapeShdwShow=0;ShapeShdwObliqueAngle='0 deg'}
$inner=[ordered]@{};foreach($key in $shadow.Keys){$inner[$key]=$shadow[$key]};$inner.ShapeShdwType=3;$inner.ShapeShdwOffsetX='0.25 in';$inner.ShapeShdwOffsetY='-0.25 in'
# A disc and a bar half as strong, on nothing.
$picture=Join-Path $directory 'disc.png'
$bitmap=New-Object Drawing.Bitmap 64,64,([Drawing.Imaging.PixelFormat]::Format32bppArgb)
$graphics=[Drawing.Graphics]::FromImage($bitmap);$graphics.Clear([Drawing.Color]::Transparent)
$graphics.FillEllipse((New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(255,0,0,200))),8,8,48,48)
$graphics.FillRectangle((New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(128,0,0,200))),0,26,64,12)
$graphics.Dispose();$bitmap.Save($picture,[Drawing.Imaging.ImageFormat]::Png);$bitmap.Dispose()
$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
try {
 $app.AlertResponse=7
 $document=$app.Documents.Add('')
 $document.Creator='Test User'
 $script:cases=@()
 $width=5;$cell=3
 function New-Box($page,[double]$x,[double]$y,[double]$w=1,[double]$h=0.8,[Collections.IDictionary]$cells=@{}){
  $shape=$page.DrawRectangle($x,$y,$x+$w,$y+$h);Set-Cells $shape $plain;Set-Cells $shape $cells;return $shape
 }
 # Corner marks pin the exported area to the whole page.
 function New-Page([string]$name,[int]$columns,[int]$rows){
  $page=if($document.Pages.Count -eq 1 -and $document.Pages.Item(1).Shapes.Count -eq 0){$document.Pages.Item(1)}else{$document.Pages.Add()}
  $page.Name=$name;$script:columns=$columns;$script:rows=$rows;$script:index=0;$script:page=$page
  $page.PageSheet.CellsU('PageWidth').ResultIU=$width*$columns;$page.PageSheet.CellsU('PageHeight').ResultIU=$cell*$rows
  New-Box $page 0 0 0.02 0.02 @{FillForegnd='RGB(0,0,0)'} | Out-Null
  New-Box $page ($width*$columns-0.02) ($cell*$rows-0.02) 0.02 0.02 @{FillForegnd='RGB(0,0,0)'} | Out-Null
 }
 function Next-Place([string]$name){
  $x=$width*($script:index % $script:columns);$y=$cell*($script:rows-1-[Math]::Floor($script:index/$script:columns));$script:index++
  $script:cases+=,[ordered]@{name=$name;page=$script:page.NameU;x=$x;y=$y}
  return @(($x+0.7),($y+1.1))
 }
 function Set-Name($shape,[string]$name){$shape.NameU=$name;$shape.Name=$name}
 function Add-Text($shape){$shape.Text='Ab';Set-Cells $shape @{'Char.Size'='48 pt';'Char.Color'='RGB(0,0,128)'}}
 function Add-Picture($at,[Collections.IDictionary]$cells){
  $shape=$script:page.Import($picture);Set-Cells $shape @{Width='1 in';Height='1 in'}
  $shape.CellsU('PinX').ResultIU=[double]($at[0]+0.5);$shape.CellsU('PinY').ResultIU=[double]($at[1]+0.5);Set-Cells $shape $cells;return $shape
 }
 function Add-Group($shapes,[Collections.IDictionary]$cells){
  $selection=$script:page.CreateSelection(0);foreach($shape in $shapes){$selection.Select($shape,2)}
  $group=$selection.Group();Set-Cells $group $plain;Set-Cells $group $cells;return $group
 }
 New-Page 'outer' 4 6
 foreach($case in @(
  @('scaled',@{ShapeShdwScaleFactor='50%'}),@('scaled, line, turned',@{ShapeShdwScaleFactor='150%';LinePattern=1;Angle='30 deg'}),
  @('scaled too far',@{ShapeShdwScaleFactor='300%'}),@('without a size',@{ShapeShdwScaleFactor='0%'}),
  @('oblique',@{ShapeShdwType=2;ShapeShdwObliqueAngle='30 deg'}),@('oblique, line, turned',@{ShapeShdwType=2;ShapeShdwObliqueAngle='-30 deg';LinePattern=1;Angle='20 deg'}),
  @('oblique, scaled',@{ShapeShdwType=2;ShapeShdwObliqueAngle='45 deg';ShapeShdwScaleFactor='50%'}),@('oblique, below',@{ShapeShdwType=2;ShapeShdwObliqueAngle='120 deg'}),
  @('plain with an angle',@{ShapeShdwObliqueAngle='30 deg'}),@('blurred',@{ShapeShdwBlur='18 pt'}),
  @('half clear',@{FillForegndTrans='50%';LineColorTrans='50%';LinePattern=1}))){
  $at=Next-Place $case[0];$shape=New-Box $script:page $at[0] $at[1] 1 0.8 $shadow;Set-Cells $shape $case[1];Set-Name $shape $case[0]
 }
 foreach($case in @(@('arrow',@{}),@('arrow, scaled',@{ShapeShdwScaleFactor='50%'}))){
  $at=Next-Place $case[0];$shape=$script:page.DrawLine($at[0],$at[1],$at[0]+1,$at[1]+0.6);Set-Cells $shape $plain;Set-Cells $shape $shadow
  Set-Cells $shape @{LinePattern=1;LineWeight='4 pt';EndArrow=4;EndArrowSize=3};Set-Cells $shape $case[1];Set-Name $shape $case[0]
 }
 foreach($case in @(@('text',@{FillPattern=0}),@('text, scaled',@{FillPattern=0;ShapeShdwScaleFactor='50%'}),@('text of a clear fill',@{FillForegndTrans='100%'}))){
  $at=Next-Place $case[0];$shape=New-Box $script:page $at[0] $at[1] 1 0.8 $shadow;Add-Text $shape;Set-Cells $shape $case[1];Set-Name $shape $case[0]
 }
 foreach($case in @(@('picture',@{}),@('picture, oblique',@{ShapeShdwType=2;ShapeShdwObliqueAngle='30 deg'}))){
  $at=Next-Place $case[0];$shape=Add-Picture $at $shadow;Set-Cells $shape $case[1];Set-Name $shape $case[0]
 }
 foreach($case in @(@('group, itself',@{}),@('group, whole',@{ShapeShdwShow=2}),@('group, whole, scaled',@{ShapeShdwShow=1;ShapeShdwScaleFactor='50%'}))){
  $at=Next-Place $case[0];$one=Add-Picture @(($at[0]-0.3),$at[1]) @{};$two=New-Box $script:page ($at[0]+0.7) $at[1] 0.4 0.4 @{};Add-Text $two
  $shape=Add-Group @($one,$two) $shadow;Set-Cells $shape $case[1];Set-Name $shape $case[0]
 }
 New-Page 'inner' 4 2
 foreach($case in @(@('inner',@{}),@('inner, blurred',@{ShapeShdwBlur='18 pt'}),@('inner, half clear',@{ShdwForegndTrans='50%'}),@('inner, turned',@{Angle='180 deg'}),@('inner, scaled',@{ShapeShdwScaleFactor='50%'}),@('inner, still',@{ShapeShdwOffsetX='0 in';ShapeShdwOffsetY='0 in'}))){
  $at=Next-Place $case[0];$shape=New-Box $script:page $at[0] $at[1] 1 0.8 $inner;Set-Cells $shape $case[1];Set-Name $shape $case[0]
 }
 foreach($show in 0,2){
  $at=Next-Place "inner, group $show";$one=New-Box $script:page $at[0] $at[1] 0.5 0.8;$two=New-Box $script:page ($at[0]+0.5) $at[1] 0.5 0.8
  $shape=Add-Group @($one,$two) $inner;Set-Cells $shape @{ShapeShdwShow=$show};Set-Name $shape "inner, group $show"
 }
 foreach($page in $document.Pages){
  $file=Join-Path $directory "$($page.NameU).png";$page.Export($file)
  $image=New-Object Drawing.Bitmap $file
  try{foreach($case in $script:cases|Where-Object{$_.page -eq $page.NameU}){
   $height=$page.PageSheet.CellsU('PageHeight').ResultIU
   $left=[int](96*$case.x);$top=[int](96*($height-$case.y-$cell))
   if($page.NameU -eq 'outer'){
    $box=[ShadowPixels]::Box($image,$left,$top,(96*$width-2),(96*$cell))
    $case.most=[Math]::Round($box[4],2)
    if($box[2] -ge 0){$case.box=@(0..3|ForEach-Object{[Math]::Round($(if($_ % 2){$height-$box[4-$_]/96}else{$box[$_]/96}),2)})}
    if($case.name -eq 'blurred'){$case.deviation=[Math]::Round([ShadowPixels]::Rise($image,$left+96*2,$left+96*3+10,[int](96*($height-$case.y-1.5)))/192,3)}
   }else{
    # Rows and columns through the shape, 0.1 inch from its left and upper edges.
    $x=$left+67;$y=[int](96*($height-$case.y-1.9))
    $case.across=[Math]::Round([ShadowPixels]::Along($image,$x,$y+10,1,0,96),2);$case.down=[Math]::Round([ShadowPixels]::Along($image,$x+10,$y,0,1,77),2)
   }
  }}finally{$image.Dispose()}
 }
 $document.SaveAs((Join-Path $directory 'shadow-kinds-native.vsdx')) | Out-Null
 [ordered]@{application='Microsoft Visio';version=$app.Version;build=$app.Build;cases=$script:cases}|ConvertTo-Json -Depth 5|Set-Content (Join-Path $directory 'shadow-kinds-native.json') -Encoding utf8
 Write-Output $directory
} finally {
 try{if($document){$document.Saved=$true;$document.Close()}}finally{$app.Quit()}
}
