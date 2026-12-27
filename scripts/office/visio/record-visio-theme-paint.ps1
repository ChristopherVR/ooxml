param([string]$OutputDirectory=(Join-Path $env:TEMP ('visio-theme-paint-'+[guid]::NewGuid().ToString('N'))))
# Records what Visio makes of the paint cells of a shape that follow the drawing's theme: the value
# of each cell and the colours of its own PNG export at named points. The drawing and its theme come
# from create-visio-theme-drawing.mjs.
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
$directory=[IO.Path]::GetFullPath($OutputDirectory)
if(Test-Path -LiteralPath $directory){throw 'Use a fresh output directory.'}
New-Item -ItemType Directory -Path $directory | Out-Null
$source=Join-Path $directory 'theme-paint-native.vsdx';$list=Join-Path $directory 'cases.json'
& node (Join-Path $PSScriptRoot 'create-visio-theme-drawing.mjs') $source $list
if($LASTEXITCODE){throw 'The drawing could not be made.'}
$drawing=Get-Content -LiteralPath $list -Raw | ConvertFrom-Json
# Inches, radians, fractions and plain numbers, as the file format saves them.
$numbers='FillPattern','FillForegndTrans','FillGradientEnabled','FillGradientDir','FillGradientAngle','LineColorTrans','LineWeight','LinePattern','LineCap','Rounding','BeginArrow','BeginArrowSize','EndArrow','EndArrowSize','LineGradientEnabled','LineGradientAngle','Char.Style','GlowSize','GlowColorTrans','SoftEdgesSize','ReflectionSize','ReflectionTrans','ReflectionDist','ReflectionBlur','BevelTopType','ShdwPattern'
$colors='FillForegnd','FillBkgnd','LineColor','Char.Color','GlowColor'
$points=[ordered]@{top=@(0.15,0.85);middle=@(0.15,0.5);bottom=@(0.15,0.15);right=@(0.85,0.5)}
$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
try {
 $app.AlertResponse=7
 # A read-only copy: the fixture stays the file the script wrote.
 $document=$app.Documents.OpenEx($source,0x82)
 function Get-Color($cell){
  $text=$cell.ResultStr('')
  if($text -match 'RGB\((\d+), ?(\d+), ?(\d+)\)'){return '#{0:x2}{1:x2}{2:x2}' -f [int]$Matches[1],[int]$Matches[2],[int]$Matches[3]}
  $entry=$document.Colors.Item([int]$text)
  return '#{0:x2}{1:x2}{2:x2}' -f $entry.Red,$entry.Green,$entry.Blue
 }
 $cases=@()
 foreach($number in 1,2){
  # visio.png is the first page, which the picture beside the fixture shows; the second is visio2.png.
  $page=$document.Pages.Item($number);$height=$drawing.heights[$number-1]
  $file=Join-Path $directory $(if($number -eq 1){'visio.png'}else{'visio2.png'});$page.Export($file)
  $bitmap=[Drawing.Bitmap]::FromFile($file)
  try {
  $scale=$bitmap.Width/$drawing.width
  foreach($case in $drawing.cases | Where-Object page -eq $number){
   $shape=$page.Shapes.ItemFromID($case.id);$cells=[ordered]@{};$pixels=[ordered]@{}
   foreach($name in $colors){$cells[$name]=Get-Color $shape.CellsU($name)}
   foreach($name in $numbers){$cells[$name]=[Math]::Round($shape.CellsU($name).ResultIU,6)}
   foreach($paint in @(@('Fill',249),@('Line',248))){
    $cells["$($paint[0])Stops"]=@(for($row=0;$row -lt 4;$row++){
     if($shape.CellsSRCExists($paint[1],$row,0,0)){
      ,@((Get-Color $shape.CellsSRC($paint[1],$row,0)),[Math]::Round($shape.CellsSRC($paint[1],$row,1).ResultIU,4),[Math]::Round($shape.CellsSRC($paint[1],$row,2).ResultIU,4))
     }
    })
   }
   foreach($key in $points.Keys){
    $color=$bitmap.GetPixel([int](($case.x+$points[$key][0])*$scale),[int](($height-$case.y-$points[$key][1])*$scale))
    $pixels[$key]='#{0:x2}{1:x2}{2:x2}' -f $color.R,$color.G,$color.B
   }
   $cases+=,[ordered]@{name=$case.name;cells=$cells;pixels=$pixels}
  }
  } finally {$bitmap.Dispose()}
 }
 # Each cell's most common value is written once, so that a case lists only what sets it apart.
 $common=[ordered]@{}
 foreach($name in @($cases[0].cells.Keys)){
  $top=$cases | ForEach-Object {ConvertTo-Json -InputObject $_.cells[$name] -Depth 4 -Compress} | Group-Object | Sort-Object Count -Descending | Select-Object -First 1
  $value=($cases | Where-Object {(ConvertTo-Json -InputObject $_.cells[$name] -Depth 4 -Compress) -ceq $top.Name} | Select-Object -First 1).cells[$name]
  foreach($case in $cases){if((ConvertTo-Json -InputObject $case.cells[$name] -Depth 4 -Compress) -ceq $top.Name){$case.cells.Remove($name)}}
  $common[$name]=$value
 }
 [ordered]@{application='Microsoft Visio';version=$app.Version;build=$app.Build;common=$common;cases=$cases} | ConvertTo-Json -Depth 6 | Set-Content (Join-Path $directory 'theme-paint-native.json') -Encoding utf8
} finally {
 try {if($document){$document.Saved=$true;$document.Close()}} finally {$app.Quit()}
}
Write-Output $directory
