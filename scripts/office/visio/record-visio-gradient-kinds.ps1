param([string]$OutputDirectory=(Join-Path $env:TEMP ('visio-gradient-kinds-'+[guid]::NewGuid().ToString('N'))))
# Records the colors Visio paints for line gradients of every direction, for rectangular fill
# gradients that stay upright in a turned shape, and for gradients without enough stops, by sampling
# its own PNG export (96 pixels an inch) of a drawing that this script makes. Points are in inches
# from the origin of the shape, before it is turned.
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'visio-native-gradient.ps1')
Add-Type -AssemblyName System.Drawing
$directory=[IO.Path]::GetFullPath($OutputDirectory)
if(Test-Path -LiteralPath $directory){throw 'Use a fresh output directory.'}
New-Item -ItemType Directory -Path $directory | Out-Null
function Set-Cells($shape,[Collections.IDictionary]$cells){foreach($key in $cells.Keys){$shape.CellsU($key).FormulaForceU=[string]$cells[$key]}}
$plain=[ordered]@{FillPattern=1;FillForegnd='RGB(255,255,0)';FillForegndTrans='0%';FillGradientEnabled=0;LinePattern=1;LineColor='RGB(255,0,255)';LineWeight='0.15 in';LineGradientEnabled=0;Rounding='0 in';ShdwPattern=0}
$shadow=[ordered]@{ShdwPattern=1;ShdwForegnd='RGB(0,160,0)';ShdwForegndTrans='0%';ShapeShdwType=1;ShapeShdwOffsetX='0.3 in';ShapeShdwOffsetY='-0.3 in';ShapeShdwScaleFactor='100%';ShapeShdwBlur='0 pt';ShapeShdwShow=0}
$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
try {
 $app.AlertResponse=7
 $document=$app.Documents.Add('');$document.Creator='Test User'
 $page=$document.Pages.Item(1);$page.Name='gradients';$columns=8;$rows=4
 $page.PageSheet.CellsU('PageWidth').ResultIU=2*$columns;$page.PageSheet.CellsU('PageHeight').ResultIU=2*$rows
 # Corner marks pin the exported area to the whole page.
 foreach($at in @(0,0),@((2*$columns-0.02),(2*$rows-0.02))){$mark=$page.DrawRectangle($at[0],$at[1],$at[0]+0.02,$at[1]+0.02);Set-Cells $mark $plain;Set-Cells $mark @{LinePattern=0;FillForegnd='RGB(0,0,0)'}}
 $script:cases=@();$script:index=0
 function Add-Case([string]$name,[scriptblock]$change,[switch]$Triangle,$points){
  $x=2*($script:index % $columns)+0.45;$y=2*[Math]::Floor($script:index/$columns)+0.6;$script:index++
  $shape=if($Triangle){[double[]]$corners=@($x,$y,($x+1),$y,$x,($y+0.8),$x,$y);$page.DrawPolyline([ref]$corners,8)}else{$page.DrawRectangle($x,$y,$x+1,$y+0.8)}
  Set-Cells $shape $plain;. $change $shape;$shape.NameU=$name;$shape.Name=$name
  $script:cases+=,[ordered]@{name=$name;shape=$shape;points=$points}
 }
 # Leaves only the first rows, and gives them these colors.
 function Set-Stops($shape,[string]$paint,[string[]]$colors){
  $section=if($paint -eq 'Line'){248}else{249}
  if(!$shape.SectionExists($section,1)){$shape.AddSection($section)|Out-Null}
  while($shape.RowCount($section) -gt $colors.Count){$shape.DeleteRow($section,$shape.RowCount($section)-1)}
  while($shape.RowCount($section) -lt $colors.Count){$shape.AddRow($section,-1,0)|Out-Null}
  for($row=0;$row -lt $colors.Count;$row++){$shape.CellsSRC($section,$row,0).FormulaU=$colors[$row];$shape.CellsSRC($section,$row,1).FormulaU='0%';$shape.CellsSRC($section,$row,2).FormulaU=[string](100*$row)+'%'}
 }
 $blend=@('RGB(255,0,0)','RGB(0,0,255)')
 $edge=@(@(0,0),@(0.25,0),@(0.5,0),@(0.75,0),@(1,0),@(1,0.2),@(1,0.4),@(1,0.6),@(1,0.8),@(0.7,0.8),@(0.4,0.8),@(0,0.8),@(0,0.5),@(0,0.25))
 $area=@();foreach($x in 0.12,0.3,0.5,0.7,0.88){foreach($y in 0.12,0.3,0.5,0.68){$area+=,@($x,$y)}}
 $corner=@(@(0.12,0.12),@(0.3,0.15),@(0.15,0.4),@(0.3,0.4),@(0.6,0.15),@(0.4,0.3))
 foreach($direction in 0..13){Add-Case "line direction $direction" {param($shape);Set-Stops $shape 'Line' $blend;Set-Cells $shape @{LineGradientEnabled=1;LineGradientDir=$direction}} -points $edge}
 foreach($direction in 3,7,10){Add-Case "line direction $direction beside a fill" {param($shape);Set-Stops $shape 'Line' $blend;Set-Stops $shape 'Fill' $blend;Set-Cells $shape @{LineGradientEnabled=1;LineGradientDir=$direction;FillGradientEnabled=1}} -points $edge}
 foreach($direction in 8..12){Add-Case "upright fill direction $direction" {param($shape);Set-Stops $shape 'Fill' $blend;Set-Cells $shape @{LinePattern=0;FillGradientEnabled=1;FillGradientDir=$direction;RotateGradientWithShape=0;Angle='30 deg'}} -points $area}
 Add-Case 'upright fill of a triangle' {param($shape);Set-Stops $shape 'Fill' $blend;Set-Cells $shape @{LinePattern=0;FillGradientEnabled=1;FillGradientDir=10;RotateGradientWithShape=0;Angle='-20 deg';FlipX=1}} -Triangle -points $corner
 $few=@(@(0,0.4),@(0.5,0.4),@(1.2,0.3))
 Add-Case 'line without stops of its own' {param($shape);Set-Cells $shape $shadow;Set-Cells $shape @{LineGradientEnabled=1;LineColorTrans='80%'}} -points $few
 Add-Case 'line with one stop' {param($shape);Set-Stops $shape 'Line' @('RGB(255,0,0)');Set-Cells $shape $shadow;Set-Cells $shape @{LineGradientEnabled=1;FillPattern=0}} -points $few
 Add-Case 'line with one stop, filled' {param($shape);Set-Stops $shape 'Line' @('RGB(255,0,0)');Set-Cells $shape $shadow;Set-Cells $shape @{LineGradientEnabled=1}} -points $few
 Add-Case 'line with no stop' {param($shape);Set-Stops $shape 'Line' @();Set-Cells $shape $shadow;Set-Cells $shape @{LineGradientEnabled=1}} -points $few
 Add-Case 'fill with no stop' {param($shape);Set-Stops $shape 'Fill' @();Set-Cells $shape $shadow;Set-Cells $shape @{FillGradientEnabled=1}} -points $few
 # Beside a fill, from a corner: past the outline as well.
 $past=@(@(-0.05,0.2),@(-0.05,0.6),@(0.05,0.2),@(0.05,0.6),@(1.05,0.2),@(1.05,0.6),@(0.95,0.2),@(0.3,-0.05),@(0.7,-0.05),@(0.3,0.05),@(0.3,0.85),@(0.7,0.85),@(0.7,0.75),@(-0.03,-0.03),@(1.03,-0.03),@(-0.03,0.83),@(1.03,0.83))
 foreach($direction in 8,9,11,12){Add-Case "line direction $direction beside a fill, on both sides" {param($shape);Set-Stops $shape 'Line' $blend;Set-Stops $shape 'Fill' $blend;Set-Cells $shape @{LineGradientEnabled=1;LineGradientDir=$direction;FillGradientEnabled=1}} -points $past}
 $file=Join-Path $directory 'gradient-kinds.png';$page.Export($file)
 $image=New-Object Drawing.Bitmap $file
 try{foreach($case in $script:cases){
  $shape=$case.shape;$case.Remove('shape')
  $case.colors=@(foreach($point in $case.points){
   $x=0.0;$y=0.0;$shape.XYToPage($point[0],$point[1],[ref]$x,[ref]$y)
   $color=$image.GetPixel([int][Math]::Floor($x*96),[int][Math]::Floor((2*$rows-$y)*96));'#{0:x2}{1:x2}{2:x2}' -f $color.R,$color.G,$color.B})
 }}finally{$image.Dispose()}
 $document.SaveAs((Join-Path $directory 'gradient-kinds-native.vsdx')) | Out-Null
 [ordered]@{application='Microsoft Visio';version=$app.Version;build=$app.Build;cases=$script:cases}|ConvertTo-Json -Depth 5|Set-Content (Join-Path $directory 'gradient-kinds-native.json') -Encoding utf8
 Write-Output $directory
} finally {
 try{if($document){$document.Saved=$true;$document.Close()}}finally{$app.Quit()}
}
