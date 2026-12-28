param([string]$OutputDirectory=(Join-Path $env:TEMP ('visio-half-transparent-'+[guid]::NewGuid().ToString('N'))))
# Records the colors Visio paints for the classic gradients (fill patterns 25 to 40), opaque and half
# transparent, and for the reflections of shapes that are see-through or have text, by sampling its own
# PNG export (96 pixels an inch) of a drawing that this script makes. Points are in inches from the
# lower left corner of the shape; those of a reflection lie below it.
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
$directory=[IO.Path]::GetFullPath($OutputDirectory)
if(Test-Path -LiteralPath $directory){throw 'Use a fresh output directory.'}
New-Item -ItemType Directory -Path $directory | Out-Null
function Set-Cells($shape,[Collections.IDictionary]$cells){foreach($key in $cells.Keys){$shape.CellsU($key).FormulaForceU=[string]$cells[$key]}}
$plain=[ordered]@{FillPattern=1;FillForegnd='RGB(255,0,0)';FillForegndTrans='0%';FillGradientEnabled=0;LinePattern=0;LineColor='RGB(0,0,255)';LineWeight='0.2 in';LineGradientEnabled=0;Rounding='0 in';ShdwPattern=0}
$reflection=[ordered]@{ReflectionTrans='30%';ReflectionSize='100%';ReflectionDist='0 pt';ReflectionBlur='0 pt'}
$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
try {
 $app.AlertResponse=7
 $document=$app.Documents.Add('');$document.Creator='Test User';$columns=8;$script:cases=@()
 function New-CasePage([string]$name,[int]$rows){
  $page=if($script:cases.Count){$document.Pages.Add()}else{$document.Pages.Item(1)}
  $page.Name=$name;$page.PageSheet.CellsU('PageWidth').ResultIU=[double](2*$columns);$page.PageSheet.CellsU('PageHeight').ResultIU=[double](2.5*$rows)
  # Corner marks pin the exported area to the whole page.
  foreach($at in @(0,0),@((2*$columns-0.02),(2.5*$rows-0.02))){$mark=$page.DrawRectangle($at[0],$at[1],$at[0]+0.02,$at[1]+0.02);Set-Cells $mark $plain;Set-Cells $mark @{FillForegnd='RGB(0,0,0)'}}
  $script:page=$page;$script:rows=$rows;$script:index=0
 }
 function Add-Case([string]$name,$cells,$points,[string]$text=''){
  $x=2*($script:index % $columns)+0.5;$y=2.5*($script:rows-1-[Math]::Floor($script:index/$columns))+1.3;$script:index++
  $shape=$script:page.DrawRectangle($x,$y,$x+1.2,$y+0.8);Set-Cells $shape $plain
  if($text){$shape.Text=$text;Set-Cells $shape @{'Char.Size'='40 pt';'Char.Color'='RGB(0,0,255)';'Char.Style'='1'}}
  Set-Cells $shape $cells;$shape.NameU=$name;$shape.Name=$name
  $script:cases+=,[ordered]@{page=$script:page.NameU;name=$name;x=$x;y=$y;points=$points}
 }
 $area=@();foreach($share in 0.06,0.2,0.35,0.5,0.65,0.8,0.94){$area+=,@([Math]::Round(1.2*$share,3),0.3);$area+=,@(0.5,[Math]::Round(0.8*$share,3))}
 New-CasePage 'classic' 4
 foreach($pattern in 25..40){foreach($trans in 0,50){Add-Case "pattern $pattern, $trans%" @{FillPattern=$pattern;FillBkgnd='RGB(0,0,255)';FillForegndTrans="$trans%";FillBkgndTrans="$trans%"} $area}}
 New-CasePage 'reflections' 2
 # In the shape, down its reflection, on the letter, on both halves of the line and beside it.
 $below=@(@(0.3,0.4),@(0.3,-0.25),@(0.3,-0.4),@(0.3,-0.6),@(0.3,-0.9),@(0.6,-0.6),@(-0.05,-0.4),@(0.05,-0.4),@(1.35,-0.4))
 Add-Case 'opaque' $reflection $below
 Add-Case 'fill 50%' ($reflection+@{FillForegndTrans='50%'}) $below
 Add-Case 'fill 80%' ($reflection+@{FillForegndTrans='80%'}) $below
 Add-Case 'line 50%' ($reflection+@{LinePattern=1;LineColorTrans='50%'}) $below
 Add-Case 'fill and line 50%' ($reflection+@{LinePattern=1;LineColorTrans='50%';FillForegndTrans='50%'}) $below
 Add-Case 'only a line 50%' ($reflection+@{FillPattern=0;LinePattern=1;LineColorTrans='50%'}) $below
 $clear=[ordered]@{}+$reflection;$clear.ReflectionTrans='0%';Add-Case 'fill 50%, reflection 0%' ($clear+@{FillForegndTrans='50%'}) $below
 $faint=[ordered]@{}+$reflection;$faint.ReflectionTrans='60%';Add-Case 'fill 50%, reflection 60%' ($faint+@{FillForegndTrans='50%'}) $below
 $half=[ordered]@{}+$reflection;$half.ReflectionSize='50%';Add-Case 'fill 50%, size 50%' ($half+@{FillForegndTrans='50%'}) $below
 # The letter is wide enough for its stem to be sampled.
 Add-Case 'text on a fill' $reflection $below 'I'
 Add-Case 'text on a fill 50%' ($reflection+@{FillForegndTrans='50%'}) $below 'I'
 Add-Case 'text without a fill' ($reflection+@{FillPattern=0}) $below 'I'
 Add-Case 'text 50% without a fill' ($reflection+@{FillPattern=0;'Char.ColorTrans'='50%'}) $below 'I'
 foreach($page in $document.Pages){
  $file=Join-Path $directory ($page.NameU+'.png');$page.Export($file);$height=$page.PageSheet.CellsU('PageHeight').ResultIU
  $image=New-Object Drawing.Bitmap $file
  try{foreach($case in $script:cases | Where-Object {$_.page -eq $page.NameU}){
   $case.colors=@(foreach($point in $case.points){
    $color=$image.GetPixel([int][Math]::Floor(($case.x+$point[0])*96),[int][Math]::Floor(($height-$case.y-$point[1])*96));'#{0:x2}{1:x2}{2:x2}' -f $color.R,$color.G,$color.B})
  }}finally{$image.Dispose()}
 }
 $document.SaveAs((Join-Path $directory 'half-transparent-native.vsdx')) | Out-Null
 [ordered]@{application='Microsoft Visio';version=$app.Version;build=$app.Build;cases=$script:cases}|ConvertTo-Json -Depth 5|Set-Content (Join-Path $directory 'half-transparent-native.json') -Encoding utf8
 Write-Output $directory
} finally {
 try{if($document){$document.Saved=$true;$document.Close()}}finally{$app.Quit()}
}
