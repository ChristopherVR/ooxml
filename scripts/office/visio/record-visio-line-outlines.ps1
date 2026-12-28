param([string]$OutputDirectory=(Join-Path $env:TEMP ('visio-line-outlines-'+[guid]::NewGuid().ToString('N'))))
# Records where Visio paints a line: the strands of double, thick-thin and triple lines (CompoundType),
# where the dashes of closed outlines start, the corners of lines with each cap, and arrowheads on
# geometry sections with stray, repeated or missing extents. Each case is a cell of 2 by 2 inches of its
# own PNG export (96 pixels an inch), sampled every 4 pixels from the top left: `ink` has a bit for each
# dark sample, and `sure` one for each sample with all pixels around it alike. Both are base64, rows of
# 48 bits, the most significant bit first.
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
$directory=[IO.Path]::GetFullPath($OutputDirectory)
if(Test-Path -LiteralPath $directory){throw 'Use a fresh output directory.'}
New-Item -ItemType Directory -Path $directory | Out-Null
$invariant=[cultureinfo]::InvariantCulture
function Set-Cells($shape,[Collections.IDictionary]$cells){foreach($key in $cells.Keys){$shape.CellsU($key).FormulaForceU=[string]$cells[$key]}}
$plain=[ordered]@{FillPattern=1;FillForegnd='RGB(255,255,0)';FillForegndTrans='0%';FillGradientEnabled=0;LinePattern=1;LineColor='RGB(0,0,0)';LineWeight='0.12 in';LineGradientEnabled=0;Rounding='0 in';ShdwPattern=0}
$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
try {
 $app.AlertResponse=7
 $document=$app.Documents.Add('');$document.Creator='Test User'
 $script:cases=@();$columns=8
 function New-CasePage([string]$name,[int]$rows){
  $page=if($script:cases.Count){$document.Pages.Add()}else{$document.Pages.Item(1)}
  $page.Name=$name;$page.PageSheet.CellsU('PageWidth').ResultIU=2*$columns;$page.PageSheet.CellsU('PageHeight').ResultIU=2*$rows
  # Corner marks pin the exported area to the whole page.
  foreach($at in @(0,0),@((2*$columns-0.02),(2*$rows-0.02))){$mark=$page.DrawRectangle($at[0],$at[1],$at[0]+0.02,$at[1]+0.02);Set-Cells $mark $plain;Set-Cells $mark @{LinePattern=0;FillForegnd='RGB(0,0,0)'}}
  $script:page=$page;$script:rows=$rows;$script:index=0
 }
 # Rows of one geometry section, in inches: a letter (M, L or A) and its numbers, A with its bow.
 function Set-Rows($shape,[string]$path){
  $shape.CellsU('Width').FormulaForceU='1 in';$shape.CellsU('Height').FormulaForceU='1 in'
  while($shape.RowCount(10) -gt 1){$shape.DeleteRow(10,1)}
  foreach($command in $path -split '(?=[MLA])' | Where-Object {$_}){
   $row=$shape.AddRow(10,-2,@{M=138;L=139;A=140}[$command.Substring(0,1)]);$column=0
   foreach($value in $command.Substring(1).Trim() -split ' '){$shape.CellsSRC(10,$row,$column++).FormulaU="$value in"}
  }
 }
 function Add-Case([string]$name,$cells,[string]$path=''){
  $column=$script:index % $columns;$row=[Math]::Floor($script:index/$columns);$script:index++
  $x=2*$column+0.5;$y=2*($script:rows-1-$row)+0.5;$page=$script:page
  $shape=if($path -eq 'oval'){$page.DrawOval($x,$y,$x+1,$y+0.8)}else{$page.DrawRectangle($x,$y,$x+1,$y+0.8)}
  if($path -and $path -ne 'oval'){Set-Rows $shape $path;$shape.CellsU('PinX').FormulaForceU=[string]::Format($invariant,'{0} in',$x+0.5);$shape.CellsU('PinY').FormulaForceU=[string]::Format($invariant,'{0} in',$y+0.5)}
  Set-Cells $shape $plain;Set-Cells $shape $cells
  # What does not close is not filled; only such a section has arrowheads.
  if($cells.Contains('NoFill')){throw 'Use FillPattern.'}
  if($cells['FillPattern'] -eq 0){$shape.CellsSRC(10,0,0).FormulaU='1'}
  $shape.NameU=$name;$shape.Name=$name
  $script:cases+=,[ordered]@{page=$page.NameU;name=$name;column=$column;row=$row}
 }
 $line='M0 0.4 L1 0.4';$open='M0 0 L1 0 L1 0.8 L0.2 0.8';$triangle='M0 0 L1 0 L0.5 0.8 L0 0';$hollow=@{FillPattern=0}
 New-CasePage 'compound' 4
 foreach($type in 1..5){Add-Case "line type $type" ($hollow+@{CompoundType=$type;LineWeight='0.3 in'}) $line}
 Add-Case 'line type 2, flat' ($hollow+@{CompoundType=2;LineWeight='0.3 in';LineCap=1}) $line
 Add-Case 'line type 2, extended' ($hollow+@{CompoundType=2;LineWeight='0.3 in';LineCap=2}) $line
 Add-Case 'arc type 2' ($hollow+@{CompoundType=2;LineWeight='0.3 in'}) 'M0 0.2 A1 0.2 -0.3'
 foreach($type in 1..4){Add-Case "box type $type" @{CompoundType=$type;LineWeight='0.24 in'}}
 Add-Case 'box type 2, flat' @{CompoundType=2;LineWeight='0.24 in';LineCap=1}
 Add-Case 'box type 1, rounded' @{CompoundType=1;LineWeight='0.24 in';Rounding='0.25 in'}
 Add-Case 'oval type 3' @{CompoundType=3;LineWeight='0.24 in'} 'oval'
 Add-Case 'triangle type 1' @{CompoundType=1;LineWeight='0.18 in'} $triangle
 Add-Case 'open type 3' ($hollow+@{CompoundType=3;LineWeight='0.24 in'}) $open
 Add-Case 'mirrored type 2' @{CompoundType=2;LineWeight='0.24 in';FlipX=1}
 Add-Case 'dashed line type 1' ($hollow+@{CompoundType=1;LineWeight='0.2 in';LinePattern=9}) 'M-0.2 0.4 L1.2 0.4'
 Add-Case 'dashed box type 1' @{CompoundType=1;LineWeight='0.16 in';LinePattern=2}
 Add-Case 'dashed box type 2, flat' @{CompoundType=2;LineWeight='0.2 in';LinePattern=2;LineCap=1}
 Add-Case 'dashed oval type 1' @{CompoundType=1;LineWeight='0.16 in';LinePattern=2} 'oval'
 Add-Case 'dots type 1' @{CompoundType=1;LineWeight='0.16 in';LinePattern=3}
 Add-Case 'arrow type 1' ($hollow+@{CompoundType=1;LineWeight='0.18 in';EndArrow=4;EndArrowSize=0}) 'M-0.2 0.4 L1.2 0.4'
 Add-Case 'line type 1, thin' ($hollow+@{CompoundType=1;LineWeight='1 pt'}) $line
 New-CasePage 'dashes' 3
 foreach($cap in 0..2){Add-Case "box cap $cap" @{LinePattern=2;LineCap=$cap}}
 foreach($cap in 0..2){Add-Case "triangle cap $cap" @{LinePattern=2;LineCap=$cap} $triangle}
 Add-Case 'oval cap 0' @{LinePattern=2} 'oval'
 Add-Case 'oval cap 1' @{LinePattern=2;LineCap=1} 'oval'
 Add-Case 'box without fill' ($hollow+@{LinePattern=2})
 Add-Case 'rounded box' @{LinePattern=2;Rounding='0.2 in'}
 Add-Case 'open' ($hollow+@{LinePattern=2}) $open
 Add-Case 'not closed, filled' @{LinePattern=2} $open
 Add-Case 'clockwise box' @{LinePattern=2} 'M0 0 L0 0.8 L1 0.8 L1 0 L0 0'
 Add-Case 'last row an arc' @{LinePattern=2} 'M0 0 L1 0 L1 0.8 L0 0.8 A0 0 -0.15'
 Add-Case 'two parts' @{LinePattern=2} 'M-0.2 0 L1.2 0 L1.2 1 L-0.2 1 L-0.2 0 M0.2 0.3 L0.8 0.3 L0.8 0.7 L0.2 0.3'
 Add-Case 'dots' @{LinePattern=3} $triangle
 Add-Case 'dash dot' @{LinePattern=4;LineWeight='0.1 in'} $triangle
 Add-Case 'mirrored box' @{LinePattern=2;FlipX=1}
 Add-Case 'turned box' @{LinePattern=2;Angle='30 deg'}
 New-CasePage 'corners' 3
 $corner={param($degrees)$angle=$degrees*[Math]::PI/180;[string]::Format($invariant,'M1 0.2 L0 0.2 L{0:0.####} {1:0.####}',[Math]::Cos($angle),0.2+[Math]::Sin($angle))}
 foreach($cap in 0..2){Add-Case "box cap $cap" @{LineCap=$cap;LineWeight='0.3 in'}}
 foreach($cap in 0..2){Add-Case "open cap $cap" ($hollow+@{LineCap=$cap;LineWeight='0.3 in'}) $open}
 foreach($degrees in 90,62,58,40){Add-Case "$degrees degrees, flat" ($hollow+@{LineCap=1;LineWeight='0.3 in'}) (& $corner $degrees)}
 Add-Case '62 degrees, extended' ($hollow+@{LineCap=2;LineWeight='0.3 in'}) (& $corner 62)
 Add-Case '62 degrees, round' ($hollow+@{LineWeight='0.3 in'}) (& $corner 62)
 Add-Case 'two boxes, flat' ($hollow+@{LineCap=1;LineWeight='0.16 in'}) 'M0 0 L0.4 0 L0.4 0.8 L0 0.8 L0 0 M0.7 0 L1.1 0 L1.1 0.8 L0.7 0.8 L0.7 0'
 New-CasePage 'arrows' 4
 $both=$hollow+@{BeginArrow=4;EndArrow=4;BeginArrowSize=4;EndArrowSize=4;LineWeight='0.05 in'}
 Add-Case 'arc with room' $both 'M0 0.4 A1 0.4 0.3'
 Add-Case 'overlapping arc' $both 'M0.3 0.4 A0.6 0.4 0.15'
 Add-Case 'overlapping arc, end only' ($both+@{}) 'M0.3 0.4 A0.6 0.4 0.15';Set-Cells $script:page.Shapes.Item($script:page.Shapes.Count) @{BeginArrow=0}
 Add-Case 'stray before' $both 'M0.2 0.8 M0 0 L1 0'
 Add-Case 'two strays before' $both 'M0.2 0.8 M0.6 1 M0 0 L1 0'
 Add-Case 'stray before, in line' $both 'M-0.2 0.4 M0.1 0.4 L1 0.4'
 Add-Case 'stray after' $both 'M0 0 L1 0 M0.8 0.8'
 Add-Case 'end twice' $both 'M0 0.4 L1 0.4 L1 0.4'
 Add-Case 'start twice' $both 'M0 0.4 L0 0.4 L1 0.4'
 Add-Case 'both twice, bent' $both 'M0 0 L0 0 L1 0 L1 0.8 L1 0.8'
 Add-Case 'line and outline' $both 'M0 0 L1 0 M0.2 0.3 L0.8 0.3 L0.8 0.8 L0.2 0.8 L0.2 0.3'
 Add-Case 'outline and line' $both 'M0.2 0.3 L0.8 0.3 L0.8 0.8 L0.2 0.8 L0.2 0.3 M0 0 L1 0'
 Add-Case 'three lines' $both 'M0 0 L1 0 M0 0.4 L1 0.4 M0 0.8 L1 0.8'
 Add-Case 'line and point' $both 'M0 0 L1 0 M0.5 0.7 L0.5 0.7'
 $wide=$hollow+@{LineWeight='0.3 in'}
 Add-Case 'no extent' $wide 'M0.5 0.4 L0.5 0.4'
 Add-Case 'no extent, extended' ($wide+@{LineCap=2}) 'M0.5 0.4 L0.5 0.4'
 Add-Case 'no extent, arrowheads' $both 'M0.5 0.4 L0.5 0.4'
 Add-Case 'a thousandth of an inch' $wide 'M0.5 0.4 L0.501 0.4'
 Add-Case 'only a move-to' $both 'M0.5 0.4'
 foreach($page in $document.Pages){
  $file=Join-Path $directory ($page.NameU+'.png');$page.Export($file)
  $image=New-Object Drawing.Bitmap $file
  try{foreach($case in $script:cases | Where-Object {$_.page -eq $page.NameU}){
   $ink=New-Object byte[] 288;$sure=New-Object byte[] 288
   foreach($j in 0..47){foreach($i in 0..47){
    $x=192*$case.column+4*$i+2;$y=192*$case.row+4*$j+2;$dark=0
    foreach($dy in -1..1){foreach($dx in -1..1){if($image.GetPixel($x+$dx,$y+$dy).R -lt 128){$dark++}}}
    $bit=48*$j+$i;$mask=128 -shr ($bit % 8);$byte=[Math]::Floor($bit/8)
    if($image.GetPixel($x,$y).R -lt 128){$ink[$byte]=$ink[$byte] -bor $mask}
    if($dark -eq 0 -or $dark -eq 9){$sure[$byte]=$sure[$byte] -bor $mask}
   }}
   $case.ink=[Convert]::ToBase64String($ink);$case.sure=[Convert]::ToBase64String($sure)
  }}finally{$image.Dispose()}
 }
 $document.SaveAs((Join-Path $directory 'line-outlines-native.vsdx')) | Out-Null
 [ordered]@{application='Microsoft Visio';version=$app.Version;build=$app.Build;cases=$script:cases}|ConvertTo-Json -Depth 4|Set-Content (Join-Path $directory 'line-outlines-native.json') -Encoding utf8
 Write-Output $directory
} finally {
 try{if($document){$document.Saved=$true;$document.Close()}}finally{$app.Quit()}
}
