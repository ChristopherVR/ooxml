# The text Visio 16 gives for numbers, units, percentages and letters in ShapeSheet formulas
# (sheet-text-native.json), and the letters whose case it changes (letter-case.txt, not kept: the
# rule is in formula-number-text.ts). Each formula is typed into User.Next of the rectangle of
# sheet-values-original.vsdx.
param(
 [string]$OutputDirectory=(Join-Path $env:TEMP ('visio-sheet-text-'+[guid]::NewGuid().ToString('N'))),
 [string]$SourcePath=(Join-Path $PSScriptRoot '..\..\..\src\core\visio\__fixtures__\sheet-values-original.vsdx')
)
$ErrorActionPreference='Stop'
$directory=[IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Force -Path $directory|Out-Null
$formulas=@(
 '0.5&""','0.3&""','-0.3&""','0.06&""','0.001&""','0.0001&""','0.00005&""','100&""','(0.7+0.1)&""','(1/7)&""','0.999999999999999&""','99999999999999.9&""',
 '(Width/Height)&""','INT(Width/Height)&""','(Width*2)&""','(Width*Height)&""','(Angle*2)&""','LineWeight&""','FlipX&""','FillForegndTrans&""','Geometry1.NoFill&""','(Width>2 in)&""',
 '25%&""','(50%*2)&""','(50%*Width)&""','(1+50%)&""','INT(50%)&""','IF(1,50%,1)&""',
 'FORMAT(0.256,"0%")','FORMAT(0.256,"0.0%")','FORMAT(25%,"0.00")','FORMAT(0.3,"0.00")','FORMAT(-0.3,"0")','FORMAT(-3.456,"0.0")','FORMAT(1234.5,"#,##0.00")','FORMAT(12,"000")',
 'LineColor&""','FillForegnd&""'
)
$letters=@(0x73,0x74,0xdf,0xe9,0x131,0xff,0x3b1,0x3c2,0x1fb3,0x10d0,0x130,0x391,0x3a3,0xc9,0x1e9e)|ForEach-Object{[char]$_}
$formulas+=('UPPER("'+(-join $letters)+'")');$formulas+=('LOWER("'+(-join $letters)+'")')
$formulas+=('UPPER("'+(-join $letters[0..7])+'")');$formulas+=('LOWER("'+(-join $letters[10..14])+'")')
$app=New-Object -ComObject Visio.InvisibleApp
$document=$null
try {
 $app.AlertResponse=7;$app.EventsEnabled=0
 $copy=Join-Path $directory 'source.vsdx';Copy-Item -LiteralPath ([IO.Path]::GetFullPath($SourcePath)) -Destination $copy -Force
 $document=$app.Documents.OpenEx($copy,202)
 $shape=$document.Pages.Item(1).Shapes.Item(1)
 $results=[ordered]@{}
 foreach($formula in $formulas){$shape.CellsU('User.Next').FormulaU=$formula;$results[$formula]=$shape.CellsU('User.Next').ResultStrU('')}
 [ordered]@{visio=$app.Version;shape=[string]$shape.ID;text=$results}|ConvertTo-Json -Depth 4|Set-Content -LiteralPath (Join-Path $directory 'sheet-text-native.json') -Encoding utf8
 # Every letter outside the ideographs, syllables and private areas, 100 at a time.
 $points=@(0x21)+(0x23..0x7e)+(0xa1..0x2027)+(0x2030..0x33ff)+(0xa000..0xabff)+(0xf900..0xfffd)+(0x10400..0x104ff)+(0x10c80..0x10cff)+(0x118a0..0x118df)+(0x16e40..0x16e7f)+(0x1e900..0x1e943)
 $lines=for($at=0;$at -lt $points.Count;$at+=100){
  $text=-join($points[$at..([Math]::Min($at+99,$points.Count-1))]|ForEach-Object{[char]::ConvertFromUtf32($_)})
  $row=@($points[$at].ToString('x'),$text)
  foreach($function in 'UPPER','LOWER'){$shape.CellsU('User.Next').FormulaU=$function+'("'+$text+'")';$row+=$shape.CellsU('User.Next').ResultStrU('')}
  $row -join "`t"
 }
 [IO.File]::WriteAllLines((Join-Path $directory 'letter-case.txt'),$lines)
 Write-Output "$($formulas.Count) formulas recorded with Visio $($app.Version) in $directory."
} finally {
 if($document){$document.Saved=$true;$document.Close()}
 $app.Quit()
 [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
