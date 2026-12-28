param([string]$OutputDirectory=(Join-Path $env:TEMP ('visio-line-gradient-ends-'+[guid]::NewGuid().ToString('N'))))
# Records the area Visio spans a line gradient over for each kind of line end (LineCap 0 round, 1 flat,
# 2 extended), and what is left of one on a straight line beside a fill gradient, by sampling its own PNG
# export (96 pixels an inch) of a drawing that this script makes. Points are in inches from the lower left
# corner of the shape's outline.
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
$directory=[IO.Path]::GetFullPath($OutputDirectory)
if(Test-Path -LiteralPath $directory){throw 'Use a fresh output directory.'}
New-Item -ItemType Directory -Path $directory | Out-Null
function Set-Cells($shape,[Collections.IDictionary]$cells){foreach($key in $cells.Keys){$shape.CellsU($key).FormulaForceU=[string]$cells[$key]}}
$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
try {
 $app.AlertResponse=7
 $document=$app.Documents.Add('');$document.Creator='Test User'
 $page=$document.Pages.Item(1);$page.Name='ends';$columns=8;$rows=5
 $page.PageSheet.CellsU('PageWidth').ResultIU=[double](2*$columns);$page.PageSheet.CellsU('PageHeight').ResultIU=[double](2*$rows)
 # Corner marks pin the exported area to the whole page.
 foreach($at in @(0,0),@((2*$columns-0.02),(2*$rows-0.02))){$mark=$page.DrawRectangle($at[0],$at[1],$at[0]+0.02,$at[1]+0.02);Set-Cells $mark @{LinePattern=0;FillPattern=1;FillForegnd='RGB(0,0,0)'}}
 $script:cases=@();$script:index=0
 $level=@(@(0.02,0),@(0.3,0),@(0.6,0),@(0.9,0),@(1.18,0),@(0.6,0.12),@(0.6,-0.12),@(0.6,0.06),@(0.6,-0.06))
 $past=@(@(-0.12,0),@(-0.06,0),@(-0.05,0.08),@(0.06,0),@(0.3,0),@(0.9,0.05),@(1.14,0),@(1.26,0),@(1.32,0),@(1.25,-0.08))
 $around=@(@(0,0),@(0.3,0),@(0.6,0),@(0.9,0),@(1.2,0),@(1.2,0.4),@(1.2,0.8),@(0.6,0.8),@(0,0.8),@(0,0.4),@(0.05,0.4),@(-0.05,0.4),@(0.6,0.75),@(0.6,0.85))
 $upright=@(@(0,0.02),@(0,0.3),@(0,0.6),@(0,0.98),@(0.12,0.5),@(-0.12,0.5))
 $slope=@(@(0.05,0.04),@(0.3,0.2),@(0.6,0.4),@(0.9,0.6),@(1.15,0.76))
 function Add-Case([string]$kind,[int]$cap,[int]$direction,[string]$angle,[string]$weight,[Collections.IDictionary]$more=@{},[string]$note=''){
  $x=2*($script:index % $columns)+0.4;$y=2*[Math]::Floor($script:index/$columns)+0.6;$script:index++
  switch($kind){
   'level'{$shape=$page.DrawLine($x,$y,$x+1.2,$y);$points=$level}
   'past'{$shape=$page.DrawLine($x,$y,$x+1.2,$y);$points=$past}
   'upright'{$shape=$page.DrawLine($x,$y,$x,$y+1);$points=$upright}
   'slope'{$shape=$page.DrawLine($x,$y,$x+1.2,$y+0.8);$points=$slope}
   'box'{$shape=$page.DrawRectangle($x,$y,$x+1.2,$y+0.8);$points=$around}
  }
  Set-Cells $shape @{FillPattern=0;FillGradientEnabled=0;LinePattern=1;LineWeight=$weight;LineCap=$cap;Rounding='0 in';ShdwPattern=0;RotateGradientWithShape=1;UseGroupGradient=0;LineGradientEnabled=1;LineGradientDir=$direction;LineGradientAngle=$angle}
  if($more.Count){Set-Cells $shape $more}
  for($row=0;$row -lt 2;$row++){$shape.CellsSRC(248,$row,0).FormulaForceU=@('RGB(255,0,0)','RGB(0,0,255)')[$row];$shape.CellsSRC(248,$row,2).FormulaForceU=@('0%','100%')[$row]}
  $name="$kind, cap $cap, direction $direction, $angle, $weight$note";$shape.NameU=$name;$shape.Name=$name
  $script:cases+=,[ordered]@{name=$name;x=$x;y=$y;points=$points}
 }
 foreach($cap in 0,1,2){
  Add-Case 'level' $cap 0 '0 deg' '0.3 in';Add-Case 'level' $cap 0 '90 deg' '0.3 in'
  Add-Case 'box' $cap 0 '0 deg' '0.2 in';Add-Case 'box' $cap 0 '90 deg' '0.2 in';Add-Case 'box' $cap 3 '0 deg' '0.2 in';Add-Case 'box' $cap 10 '0 deg' '0.2 in'
  Add-Case 'slope' $cap 0 '30 deg' '0.2 in'
 }
 Add-Case 'box' 1 0 '45 deg' '0.1 in'
 Add-Case 'box' 1 0 '0 deg' '0.2 in' @{Rounding='0.2 in'} ', rounded'
 Add-Case 'box' 1 0 '0 deg' '0.2 in' @{CompoundType=1} ', double'
 Add-Case 'box' 1 0 '0 deg' '0.2 in' @{LinePattern=2} ', dashed'
 $fill=@{FillGradientEnabled=1}
 foreach($cap in 0,1){foreach($angle in '0 deg','90 deg','270 deg'){Add-Case 'level' $cap 0 $angle '0.3 in' $fill ', beside a fill'}}
 Add-Case 'upright' 1 0 '0 deg' '0.3 in' $fill ', beside a fill'
 Add-Case 'upright' 1 0 '90 deg' '0.3 in' $fill ', beside a fill'
 Add-Case 'box' 1 0 '0 deg' '0.2 in' $fill ', beside a fill'
 Add-Case 'level' 1 3 '0 deg' '0.3 in' $fill ', beside a fill'
 Add-Case 'level' 1 10 '0 deg' '0.3 in' $fill ', beside a fill'
 Add-Case 'past' 0 3 '0 deg' '0.3 in' $fill ', beside a fill'
 Add-Case 'past' 2 3 '0 deg' '0.3 in' $fill ', beside a fill'
 Add-Case 'past' 0 1 '0 deg' '0.3 in' $fill ', beside a fill'
 Add-Case 'past' 0 0 '0 deg' '0.3 in' $fill ', beside a fill'
 $file=Join-Path $directory 'line-gradient-ends.png';$page.Export($file)
 $image=New-Object Drawing.Bitmap $file
 try{foreach($case in $script:cases){
  $case.colors=@(foreach($point in $case.points){
   $color=$image.GetPixel([int][Math]::Floor(($case.x+$point[0])*96),[int][Math]::Floor((2*$rows-$case.y-$point[1])*96));'#{0:x2}{1:x2}{2:x2}' -f $color.R,$color.G,$color.B})
 }}finally{$image.Dispose()}
 $document.SaveAs((Join-Path $directory 'line-gradient-ends-native.vsdx')) | Out-Null
 [ordered]@{application='Microsoft Visio';version=$app.Version;build=$app.Build;cases=$script:cases}|ConvertTo-Json -Depth 5|Set-Content (Join-Path $directory 'line-gradient-ends-native.json') -Encoding utf8
 Write-Output $directory
} finally {
 try{if($document){$document.Saved=$true;$document.Close()}}finally{$app.Quit()}
}
