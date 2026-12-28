# Draw outlines with rounded corners, periodic and damaged NURBS and edges that lie on each other, and record
# what Visio makes of them: the arcs of its own SVG export, and on a grid over each shape whether its PNG export
# is filled there. Writes outlines-native.vsdx and .json, and outlines-native-visio.png for the eye. Only
# output is measured.
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$directory = [System.IO.Path]::GetFullPath($OutputDirectory)
$null = New-Item -ItemType Directory -Force -Path $directory
$base = Join-Path $directory 'outlines-native'
$dpi = 200
$pageWidth = 20
$pageHeight = 13.4
$types = @{ M = 138; L = 139; A = 140; I = 141; E = 143; EA = 144; P = 193; N = 195; RM = 238; RL = 239; C = 236; Q = 237 }
$boxes = [ordered]@{}

# Each row is its type and the values of its cells X, Y, A, B and so on.
function Add-Outline([string]$Name, [double]$X, [double]$Y, [string[]]$Rows, [hashtable]$Cells = @{}) {
	$shape = $page.DrawRectangle($X, $Y, $X + 1, $Y + 1)
	$shape.Name = $Name
	$own = @{ FillForegnd = 'RGB(180,220,255)'; FillPattern = '1'; LinePattern = '1'; LineWeight = '0.01 in'; LineColor = 'RGB(0,0,0)'; ShdwPattern = '0' }
	foreach ($key in $own.Keys) { $shape.CellsU($key).FormulaForceU = $own[$key] }
	$shape.DeleteSection(10)
	$null = $shape.AddSection(10)
	$null = $shape.AddRow(10, 0, 137)
	$index = 1
	foreach ($row in $Rows) {
		$parts = $row -split ' ', 8
		$null = $shape.AddRow(10, $index, $types[$parts[0]])
		for ($cell = 1; $cell -lt $parts.Count; $cell++) { $shape.CellsSRC(10, $index, $cell - 1).FormulaForceU = $parts[$cell] }
		$index++
	}
	foreach ($key in $Cells.Keys) { $shape.CellsU($key).FormulaForceU = [string]$Cells[$key] }
	$script:boxes[$Name] = @($X, $Y)
}

$square = 'M 0 0', 'L 1 0', 'L 1 1', 'L 0 1', 'L 0 0'
$loop = '.75 1 0 1 NURBS(1,3,1,1,.8,1,.25,1,.2,1,.5,1)'
$bow = '1 0 1 NURBS(1,3,0,0,.3,1,0,1,.7,1,0,1)'
$rounded = [ordered]@{
	'triangle'          = 'M 0 0', 'L 1 0', 'L .5 1', 'L 0 0'
	'diamond'           = 'M .5 0', 'L 1 .5', 'L .5 1', 'L 0 .5', 'L .5 0'
	'star'              = 'M .5 1', 'L .35 .6', 'L 0 .6', 'L .3 .35', 'L .2 0', 'L .5 .2', 'L .8 0', 'L .7 .35', 'L 1 .6', 'L .65 .6', 'L .5 1'
	'hole'              = $square + @('M .2 .2', 'L .8 .2', 'L .8 .8', 'L .2 .8', 'L .2 .2')
	'open parts'        = 'M 0 0', 'L 1 0', 'L 1 1', 'M .2 .2', 'L .8 .2', 'L .8 .8'
	'joined parts'      = 'M 0 0', 'L 1 0', 'L 1 1', 'M .5 1', 'L 0 .8', 'L 0 0'
	'zigzag'            = 'M 0 0', 'L .4 1', 'L .6 .2', 'L 1 .9'
	'arcs and lines'    = 'M 0 .2', 'A 1 .2 -.2', 'L 1 .8', 'A 0 .8 .2', 'L 0 .2'
	'lens'              = 'M 0 .5', 'A 1 .5 .3', 'A 0 .5 .3'
	'repeated point'    = 'M 0 0', 'L 1 0', 'L 1 0', 'L 1 1', 'L 0 1', 'L 0 0'
	'point on a side'   = 'M 0 0', 'L .5 0', 'L 1 0', 'L 1 1', 'L .5 1', 'L 0 1', 'L 0 0'
	'start on a side'   = 'M .5 0', 'L 1 0', 'L 1 1', 'L 0 1', 'L 0 0', 'L .5 0'
	'there and back'    = 'M 0 0', 'L 1 0', 'L .2 0', 'L .2 1'
	'with an ellipse'   = $square + @('E .5 .5 .8 .5 .5 .8')
	'open'              = 'M 0 0', 'L 1 0', 'L 1 1', 'L 0 1'
	'uneven'            = 'M 0 0', 'L 1 0', 'L 1 .3', 'L 0 1', 'L 0 0'
	'elliptical arc'    = 'M 0 .3', 'EA 1 .3 .5 .1 0 2', 'L .5 1', 'L 0 .3'
	'polyline'          = 'M 0 0', 'P 1 0 POLYLINE(0,0,1,1,.6,1)', 'L 0 0'
	'nurbs'             = 'M 0 .2', "N 1 .2 0 $bow", 'L .5 0', 'L 0 .2'
	'cubic'             = 'M 0 .2', 'C 1 .2 .1 .9 .4 1', 'L .5 0', 'L 0 .2'
	'quadratic'         = 'M 0 .2', 'Q 1 .2 .2 1', 'L .5 0', 'L 0 .2'
	'relative'          = 'RM 0 0', 'RL 1 0', 'RL .5 1', 'RL 0 0'
	'trailing move'     = $square + @('M .5 .5')
	'closed twice'      = $square + @('L 0 0')
	'move on the way'   = 'M 0 0', 'L 1 0', 'M 1 0', 'L 1 1', 'L 0 1', 'L 0 0'
	'almost closed'     = 'M 0 0', 'L 1 0', 'L 1 1', 'L 0 1', 'L 0 0.0001'
	'arc then line'     = 'M 0 .2', 'A 1 .2 .2', 'L 1 1'
	'line then arc'     = 'M 0 1', 'L 0 .2', 'A 1 .2 .2'
	'arc against arc'   = 'M 0 .5', 'A 1 .5 .1', 'A 1 1 -.1'
	'bow between lines' = 'M 0 1', 'L 0 .4', 'A 1 .4 .4', 'L 1 1'
}
$curves = [ordered]@{
	'loop then line'       = 'M 1 0', "N 0 .6 $loop", 'L .5 .3'
	'line then loop'       = 'M .2 .2', 'L 1 0', "N 0 .6 $loop"
	'line then two loops'  = 'M .2 .2', 'L 1 0', "N 0 .6 $loop", "N .4 .4 $loop"
	'half open loop'       = 'M .2 .2', 'L 1 0', 'N 0 .6 .75 1 0 1 NURBS(1,3,1,1,.8,1,0,1,.2,1,.5,1)'
	'loop'                 = 'M 0 0', 'N 1 0 .75 1 0 1 NURBS(1,3,1,1,.5,1,.25,1,0,1,.5,1)'
	'falling knots'        = 'M 0 0', 'N 1 .5 .4 1 0 1 NURBS(1,2,1,1,.2,1,0,1,.5,1,.6,1)', 'L .5 1', 'L 0 0'
	'knot too often'       = 'M 0 0', 'N 1 .5 .5 1 0 1 NURBS(1,2,1,1,.2,1,0,1,.5,1,.5,1,.7,.4,.5,1)', 'L .5 1', 'L 0 0'
	'knots all the same'   = 'M 0 0', 'N 1 .5 0 1 0 1 NURBS(0,3,1,1,.2,1,0,1,.7,1,0,1)', 'L .5 1', 'L 0 0'
	'weight of nothing'    = 'M 0 0', 'N 1 .5 0 1 0 1 NURBS(1,3,1,1,.2,1,0,0,.7,1,0,1)', 'L .5 1', 'L 0 0'
	'weight below nothing' = 'M 0 0', 'N 1 .5 0 1 0 1 NURBS(1,3,1,1,.2,1,0,-1,.7,1,0,1)', 'L .5 1', 'L 0 0'
	'no control points'    = 'M 0 0', 'N 1 .5 0 1 0 1 NURBS(1,3,1,1)', 'L .5 1', 'L 0 0'
}
$edges = [ordered]@{
	'twice the same' = $square + $square
	'next to it'     = $square + @('M 1 .2', 'L 1.3 .2', 'L 1.3 .8', 'L 1 .8', 'L 1 .2')
	'spike'          = 'M 0 0', 'L 1 0', 'L 1 .7', 'L 1 1.2', 'L 1 .7', 'L 0 .7', 'L 0 0'
	'half of it'     = $square + @('M 0 0', 'L .5 0', 'L .5 1', 'L 0 1', 'L 0 0')
	'notch'          = $square + @('M .3 0', 'L .7 0', 'L .7 .5', 'L .3 .5', 'L .3 0')
	'slit'           = 'M 0 0', 'L 1 0', 'L 1 .5', 'L .4 .5', 'L 1 .5', 'L 1 1', 'L 0 1', 'L 0 0'
}
$app = New-Object -ComObject Visio.InvisibleApp
$document = $null
try {
	$app.AlertResponse = 7
	$app.EventsEnabled = 0
	$document = $app.Documents.Add('')
	$page = $document.Pages.Item(1)
	$page.PageSheet.CellsU('PageWidth').FormulaU = "$pageWidth in"
	$page.PageSheet.CellsU('PageHeight').FormulaU = "$pageHeight in"
	$paper = $page.DrawRectangle(0, 0, $pageWidth, $pageHeight)
	$paper.Name = 'paper'
	foreach ($cell in @{ FillForegnd = 'RGB(255,255,255)'; FillPattern = '1'; LinePattern = '0'; ShdwPattern = '0' }.GetEnumerator()) {
		$paper.CellsU($cell.Key).FormulaForceU = $cell.Value
	}
	$at = 0
	foreach ($size in 'small', 'large') {
		foreach ($name in $rounded.Keys) {
			Add-Outline "$name $size" (0.3 + 1.3 * ($at % 15)) (12.1 - 1.3 * [math]::Floor($at / 15)) $rounded[$name] @{ Rounding = $(if ($size -eq 'small') { '0.2 in' } else { '2 in' }) }
			$at++
		}
	}
	# Where a curve meets a corner, the radius is halved up to twice until it fits.
	foreach ($radius in 0.3, 0.4, 0.5, 0.6, 0.8, 1, 1.5) {
		Add-Outline "arc then line $radius" (0.3 + 1.3 * ($at % 15)) (12.1 - 1.3 * [math]::Floor($at / 15)) $rounded['arc then line'] @{ Rounding = "$radius in" }
		$at++
		Add-Outline "line then arc $radius" (0.3 + 1.3 * ($at % 15)) (12.1 - 1.3 * [math]::Floor($at / 15)) $rounded['line then arc'] @{ Rounding = "$radius in" }
		$at++
	}
	$at = 0
	foreach ($name in $curves.Keys) { Add-Outline $name (0.3 + 1.6 * $at) 5.2 $curves[$name]; $at++ }
	$at = 0
	$glow = @{ GlowSize = '12 pt'; GlowColor = 'RGB(255,0,0)'; GlowColorTrans = '0%' }
	foreach ($name in $edges.Keys) {
		Add-Outline "$name line" (0.6 + 2 * $at) 3 $edges[$name] $glow
		Add-Outline $name (0.6 + 2 * $at) 0.8 $edges[$name] ($glow + @{ LinePattern = '0' })
		$at++
	}
	$resolution = [ref]0; $across = [ref]0.0; $down = [ref]0.0; $units = [ref]0
	$app.Settings.GetRasterExportResolution($resolution, $across, $down, $units)
	try {
		$app.Settings.SetRasterExportResolution(3, $dpi, $dpi, 0)
		$page.Export("$base-visio.png")
	}
	finally { $app.Settings.SetRasterExportResolution($resolution.Value, $across.Value, $down.Value, $units.Value) }
	$page.Export("$base.svg")
	if (Test-Path -LiteralPath "$base.vsdx") { Remove-Item -LiteralPath "$base.vsdx" }
	$document.Creator = ''
	$null = $document.SaveAs("$base.vsdx")

	# The last path of a shape is its line. An arc is its radius and the point it runs to, from the lower left.
	$culture = [cultureinfo]::InvariantCulture
	$svg = [System.IO.File]::ReadAllText("$base.svg")
	$arcs = @{}
	foreach ($part in [regex]::Matches($svg, '(?s)<title>([^<]*)</title>.*?(?=<title>|$)')) {
		$paths = [regex]::Matches($part.Value, '<path d="([^"]*)"')
		if (-not $paths.Count) { continue }
		$arcs[$part.Groups[1].Value] = @([regex]::Matches($paths[$paths.Count - 1].Groups[1].Value, 'A([-\d.]+)\s+([-\d.]+)\s+[-\d.]+\s+\d\s+\d\s+([-\d.]+)\s+([-\d.]+)') | ForEach-Object {
				$numbers = foreach ($index in 1..4) { [double]::Parse($_.Groups[$index].Value, $culture) / 72 }
				if ($numbers[0] -eq $numbers[1]) { , @([math]::Round($numbers[0], 3), ([math]::Round($numbers[2], 3) + 0), ([math]::Round($pageHeight - $numbers[3], 3) + 0)) }
			})
	}
	# Nine by nine places from 0.1 in outside of the box: filled (#), red from a glow (r), empty (.), or mixed (?).
	$bitmap = New-Object System.Drawing.Bitmap "$base-visio.png"
	$rows = try {
		foreach ($name in $boxes.Keys) {
			$x, $y = $boxes[$name]
			$grid = foreach ($j in 8..0) {
				-join (0..8 | ForEach-Object {
						$px = [int][math]::Floor(($x - 0.1 + 0.15 * $_) * $dpi)
						$py = [int][math]::Floor(($pageHeight - $y + 0.1 - 0.15 * $j) * $dpi)
						$seen = foreach ($dx in -3, 0, 3) {
							foreach ($dy in -3, 0, 3) {
								$color = $bitmap.GetPixel($px + $dx, $py + $dy)
								if ($color.R -gt 250 -and $color.G -gt 250) { '.' }
								elseif ([math]::Abs($color.R - 180) -lt 4 -and [math]::Abs($color.G - 220) -lt 4) { '#' }
								elseif ($color.R -gt 250 -and $color.G -lt 30) { 'r' }
								else { '?' }
							}
						}
						$kinds = @($seen | Select-Object -Unique)
						if ($kinds.Count -eq 1) { $kinds[0] } else { '?' }
					})
			}
			$list = @($arcs[$name] | Where-Object { $_ } | ForEach-Object { '[' + (($_ | ForEach-Object { $_.ToString($culture) }) -join ', ') + ']' }) -join ', '
			"`t`t`"$name`": { `"arcs`": [$list], `"grid`": [" + (($grid | ForEach-Object { "`"$_`"" }) -join ', ') + '] }'
		}
	}
	finally { $bitmap.Dispose() }
	$text = "{`n`t`"producer`": `"Microsoft Visio $($app.Version) build $($app.Build)`",`n`t`"shapes`": {`n" + ($rows -join ",`n") + "`n`t}`n}`n"
	[System.IO.File]::WriteAllText("$base.json", $text, (New-Object System.Text.UTF8Encoding $false))
	Remove-Item -LiteralPath "$base.svg"
}
finally {
	if ($null -ne $document) { $document.Saved = $true; $document.Close() }
	$app.Quit()
}
