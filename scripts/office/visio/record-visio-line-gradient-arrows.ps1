param([string]$OutputDirectory=(Join-Path $env:TEMP ('visio-line-gradient-arrows-'+[guid]::NewGuid().ToString('N'))))
# Records what arrowheads do to a line gradient in Visio: how far each kind widens the area of the
# gradient, and the colors of the arrowheads themselves, by sampling its own PNG export (96 pixels an
# inch) of a drawing that this script makes. Points are in inches from the start of the line.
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
 $page=$document.Pages.Item(1);$page.Name='arrows';$columns=9;$rows=7
 $page.PageSheet.CellsU('PageWidth').ResultIU=[double](2*$columns);$page.PageSheet.CellsU('PageHeight').ResultIU=[double](1.6*$rows)
 # Corner marks pin the exported area to the whole page.
 foreach($at in @(0,0),@((2*$columns-0.02),(1.6*$rows-0.02))){$mark=$page.DrawRectangle($at[0],$at[1],$at[0]+0.02,$at[1]+0.02);Set-Cells $mark @{LinePattern=0;FillPattern=1;FillForegnd='RGB(0,0,0)'}}
 $script:cases=@();$script:index=0
 function Add-Case([string]$name,[string]$kind,[Collections.IDictionary]$cells,$points){
  $x=2*($script:index % $columns)+0.3;$y=1.6*[Math]::Floor($script:index/$columns)+0.4;$script:index++
  switch($kind){
   'line'{$shape=$page.DrawLine($x,$y,$x+1.2,$y)}
   'corner'{[double[]]$corners=@($x,$y,($x+1.2),$y,($x+1.2),($y+0.9));$shape=$page.DrawPolyline([ref]$corners,8)}
   'box'{$shape=$page.DrawRectangle($x,$y,$x+1.2,$y+0.8)}
  }
  Set-Cells $shape @{FillPattern=0;FillGradientEnabled=0;LinePattern=1;LineWeight='0.1 in';LineCap=0;Rounding='0 in';ShdwPattern=0;RotateGradientWithShape=1;UseGroupGradient=0;LineGradientEnabled=1;LineGradientDir=0;LineGradientAngle='0 deg';BeginArrowSize=2;EndArrowSize=2}
  Set-Cells $shape $cells
  # Three colors in line: Visio blends two along a curve of its own.
  while($shape.RowCount(248) -lt 3){$shape.AddRow(248,-1,0)|Out-Null}
  while($shape.RowCount(248) -gt 3){$shape.DeleteRow(248,$shape.RowCount(248)-1)}
  for($row=0;$row -lt 3;$row++){$shape.CellsSRC(248,$row,0).FormulaForceU=@('RGB(255,0,0)','RGB(128,0,128)','RGB(0,0,255)')[$row];$shape.CellsSRC(248,$row,1).FormulaForceU='0%';$shape.CellsSRC(248,$row,2).FormulaForceU=@('0%','50%','100%')[$row]}
  $shape.NameU=$name;$shape.Name=$name
  $script:cases+=,[ordered]@{name=$name;x=$x;y=$y;points=$points}
 }
 $start=@(@(0.02,0),@(0.15,0),@(0.3,0))
 foreach($code in 1..45){Add-Case "end $code" 'line' @{EndArrow=$code} $start}
 $both=@{BeginArrow=4;EndArrow=4}
 $heads=@(@(0.12,0),@(0.22,0.06),@(0.22,-0.06),@(0.4,0),@(0.8,0),@(0.98,0.06),@(0.98,-0.06),@(1.08,0))
 Add-Case 'heads' 'line' $both $heads
 Add-Case 'heads across' 'line' ($both+@{LineGradientAngle='90 deg'}) $heads
 Add-Case 'heads, flat ends' 'line' ($both+@{LineCap=1}) $heads
 Add-Case 'open heads' 'line' @{BeginArrow=1;EndArrow=1} @(@(0.1,0.1),@(0.1,-0.1),@(0.6,0),@(1.1,0.1),@(1.1,-0.1))
 Add-Case 'heads of two sizes' 'line' @{BeginArrow=4;EndArrow=4;BeginArrowSize=0;EndArrowSize=4} @(@(0.12,0),@(0.3,0),@(0.6,0),@(0.98,0.06),@(1.08,0))
 $turn=@(@(0.12,0),@(0.22,0.06),@(0.22,-0.06),@(0.6,0),@(1,0),@(1.2,0.3),@(1.14,0.68),@(1.26,0.68),@(1.2,0.78))
 Add-Case 'corner' 'corner' ($both+@{LineGradientAngle='30 deg'}) $turn
 foreach($direction in 3,8,10){Add-Case "corner, direction $direction" 'corner' ($both+@{LineGradientDir=$direction}) $turn}
 Add-Case 'box without heads' 'box' @{EndArrow=4;FillPattern=1;FillForegnd='RGB(255,255,0)'} @(@(0,0.4),@(0.3,0),@(0.6,0),@(0.9,0.8),@(1.2,0.4))
 Add-Case 'heads beside a fill' 'line' ($both+@{FillGradientEnabled=1}) @(@(0.12,0),@(0.22,0.06),@(0.22,-0.06),@(0.98,0.06),@(0.98,-0.06),@(1.08,0))
 $file=Join-Path $directory 'line-gradient-arrows.png';$page.Export($file)
 $image=New-Object Drawing.Bitmap $file
 try{foreach($case in $script:cases){
  $case.colors=@(foreach($point in $case.points){
   $color=$image.GetPixel([int][Math]::Floor(($case.x+$point[0])*96),[int][Math]::Floor((1.6*$rows-$case.y-$point[1])*96));'#{0:x2}{1:x2}{2:x2}' -f $color.R,$color.G,$color.B})
 }}finally{$image.Dispose()}
 $document.SaveAs((Join-Path $directory 'line-gradient-arrows-native.vsdx')) | Out-Null
 [ordered]@{application='Microsoft Visio';version=$app.Version;build=$app.Build;cases=$script:cases}|ConvertTo-Json -Depth 5|Set-Content (Join-Path $directory 'line-gradient-arrows-native.json') -Encoding utf8
 Write-Output $directory
} finally {
 try{if($document){$document.Saved=$true;$document.Close()}}finally{$app.Quit()}
}
