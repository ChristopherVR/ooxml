param([string]$OutputDirectory=(Join-Path $env:TEMP ('visio-thin-lines-'+[guid]::NewGuid().ToString('N'))))
# Records how much Visio paints of thin lines, solid and dashed, in its own PNG exports at 96, 192 and
# 300 pixels an inch: the black across a level line in pixels, its width by the share of it that is
# drawn. The export resolution is put back.
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
$directory=[IO.Path]::GetFullPath($OutputDirectory)
if(Test-Path -LiteralPath $directory){throw 'Use a fresh output directory.'}
New-Item -ItemType Directory -Path $directory | Out-Null
$invariant=[cultureinfo]::InvariantCulture
$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
try {
 $app.AlertResponse=7
 $document=$app.Documents.Add('');$document.Creator='Test User'
 $page=$document.Pages.Item(1);$page.Name='thin lines'
 $solid=0,0.1,0.24,0.5,0.75,0.9,1,1.1,1.15,1.3,1.5,1.8,2.25
 $fine=0.05,0.1,0.13,0.14,0.2,0.3
 $lines=@(foreach($width in $solid){,@(1,$width,0)})+@(foreach($pattern in 2,3,10,16,23){foreach($width in $fine){,@($pattern,$width,0)}})+@(foreach($cap in 1,2){foreach($width in $fine){,@(2,$width,$cap)}})
 $height=0.2*($lines.Count+1)
 $page.PageSheet.CellsU('PageWidth').ResultIU=4;$page.PageSheet.CellsU('PageHeight').ResultIU=$height
 foreach($at in @(0,0),@(3.98,($height-0.02))){$mark=$page.DrawRectangle($at[0],$at[1],$at[0]+0.02,$at[1]+0.02);$mark.CellsU('LinePattern').FormulaForceU='0';$mark.CellsU('FillPattern').FormulaForceU='1';$mark.CellsU('FillForegnd').FormulaForceU='RGB(0,0,0)';$mark.CellsU('ShdwPattern').FormulaForceU='0'}
 $cases=@();$index=0
 foreach($line in $lines){
  $y=$height-0.2*(++$index);$shape=$page.DrawLine(0.2,$y,3.8,$y)
  $shape.CellsU('LinePattern').FormulaForceU=[string]$line[0];$shape.CellsU('LineWeight').FormulaForceU=[string]::Format($invariant,'{0} pt',$line[1]);$shape.CellsU('LineCap').FormulaForceU=[string]$line[2];$shape.CellsU('LineColor').FormulaForceU='RGB(0,0,0)';$shape.CellsU('ShdwPattern').FormulaForceU='0'
  $name=[string]::Format($invariant,'pattern {0}, {1} pt, cap {2}',$line[0],$line[1],$line[2]);$shape.NameU=$name;$shape.Name=$name
  $cases+=,[ordered]@{name=$name;ink=[ordered]@{}}
 }
 $resolution=0;$across=0.0;$down=0.0;$unit=0
 $app.Settings.GetRasterExportResolution([ref]$resolution,[ref]$across,[ref]$down,[ref]$unit)
 try{foreach($dpi in 96,192,300){
  $app.Settings.SetRasterExportResolution(3,$dpi,$dpi,0)
  $file=Join-Path $directory "$dpi.png";$page.Export($file);$image=New-Object Drawing.Bitmap $file
  try{for($i=0;$i -lt $cases.Count;$i++){
   $middle=[int][Math]::Round(0.2*($i+1)*$dpi);$reach=[int](0.06*$dpi);$black=0.0;$from=[int]($dpi*0.5);$to=[int]($dpi*3.5)
   for($x=$from;$x -lt $to;$x++){for($y=$middle-$reach;$y -le $middle+$reach;$y++){$black+=1-$image.GetPixel($x,$y).R/255}}
   $cases[$i].ink["$dpi"]=[Math]::Round($black/($to-$from),3)
  }}finally{$image.Dispose()}
 }}finally{$app.Settings.SetRasterExportResolution($resolution,$across,$down,$unit)}
 $document.SaveAs((Join-Path $directory 'thin-lines-native.vsdx')) | Out-Null
 [ordered]@{application='Microsoft Visio';version=$app.Version;build=$app.Build;cases=$cases}|ConvertTo-Json -Depth 4|Set-Content (Join-Path $directory 'thin-lines-native.json') -Encoding utf8
 Write-Output $directory
} finally {
 try{if($document){$document.Saved=$true;$document.Close()}}finally{$app.Quit()}
}
