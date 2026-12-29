# Draw shapes whose custom patterns hold pictures, classic gradients, hatches and lines with arrowheads, or
# that are in 3-D themselves, and record the color of Visio's own PNG export at places of each shape where that is
# even. Writes pattern-parts-native.vsdx and .json, and pattern-parts-native-visio.png for the eye. Only
# output is measured.
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$directory = [System.IO.Path]::GetFullPath($OutputDirectory)
$null = New-Item -ItemType Directory -Force -Path $directory
$base = Join-Path $directory 'pattern-parts-native'
$dpi = 192
$pageWidth = 15
$pageHeight = 11
$boxes = [ordered]@{}

function Join-Cells([hashtable]$First, [hashtable]$Second) {
	$cells = $First.Clone()
	foreach ($key in $Second.Keys) { $cells[$key] = $Second[$key] }
	return $cells
}
function Add-Shape([string]$Kind, [string]$Name, [double]$X, [double]$Y, [hashtable]$Cells, [double]$W = 1, [double]$H = 1) {
	$shape = switch ($Kind) {
		'oval' { $page.DrawOval($X, $Y, $X + $W, $Y + $H) }
		'line' { $page.DrawLine($X, $Y, $X + $W, $Y + $H) }
		default { $page.DrawRectangle($X, $Y, $X + $W, $Y + $H) }
	}
	$shape.Name = $Name
	$own = @{ ShdwPattern = '0' }
	if ($Kind -eq 'line') { $own += @{ LinePattern = '1'; LineColor = 'RGB(0,0,0)' } }
	else { $own += @{ FillForegnd = 'RGB(150,180,220)'; FillBkgnd = 'RGB(0,100,0)'; FillPattern = '1'; LinePattern = '0' } }
	$own = Join-Cells $own $Cells
	foreach ($key in $own.Keys) { $shape.CellsU($key).FormulaForceU = [string]$own[$key] }
	$script:boxes[$Name] = @($X, $Y, $W, $H)
}
# A master with a pattern: 1 for lines, 2 for line ends, 4 for fills, and how it repeats.
function Add-Pattern([string]$Name, [int]$Flags, [scriptblock]$Draw, [double]$PageWidth = 0, [double]$PageHeight = 0) {
	$master = $document.Masters.Add()
	$master.NameU = $Name
	$master.PatternFlags = $Flags
	$own = $master.Open()
	if ($PageWidth) {
		$own.PageSheet.CellsU('PageWidth').FormulaForceU = "$PageWidth in"
		$own.PageSheet.CellsU('PageHeight').FormulaForceU = "$PageHeight in"
	}
	$null = & $Draw $own
	# Without a group the whole page of the master repeats.
	if (-not $PageWidth -and $own.Shapes.Count -gt 1) { $null = $own.CreateSelection(1).Group() }
	$own.Close()
}
function Set-All($Shape, [hashtable]$Cells) {
	foreach ($key in $Cells.Keys) { $Shape.CellsU($key).FormulaForceU = [string]$Cells[$key] }
}
function Box($Own, [double]$X, [double]$Y, [double]$Right, [double]$Top, [string]$Color, [hashtable]$More = @{}) {
	$shape = $Own.DrawRectangle($X, $Y, $Right, $Top)
	Set-All $shape (Join-Cells @{ LinePattern = 0; FillPattern = 1; ShdwPattern = 0; FillForegnd = $Color } $More)
}
function Rule($Own, [double]$X, [double]$Y, [double]$Right, [double]$Top, [string]$Color, [hashtable]$More = @{}) {
	$shape = $Own.DrawLine($X, $Y, $Right, $Top)
	Set-All $shape (Join-Cells @{ LineColor = $Color; LineWeight = '0.06 in' } $More)
}
function Picture($Own, [double]$X, [double]$Y, [double]$W, [double]$H, [hashtable]$More = @{}) {
	$shape = $Own.Import($picture)
	Set-All $shape (Join-Cells @{ PinX = "$X in"; PinY = "$Y in"; Width = "$W in"; Height = "$H in" } $More)
}
function Use([string]$Name) { return "USE(`"$Name`")" }

$picture = Join-Path $directory 'corner.png'
$corner = New-Object System.Drawing.Bitmap 40, 40
foreach ($x in 0..39) {
	foreach ($y in 0..39) {
		$dark = $x -lt 20 -and $y -lt 20
		$corner.SetPixel($x, $y, $(if ($dark) { [System.Drawing.Color]::FromArgb(0, 160, 0) } else { [System.Drawing.Color]::FromArgb(220, 220, 220) }))
	}
}
$corner.Save($picture)
$corner.Dispose()

$app = New-Object -ComObject Visio.InvisibleApp
$document = $null
try {
	$app.AlertResponse = 7
	$app.EventsEnabled = 0
	$document = $app.Documents.Add('')
	$page = $document.Pages.Item(1)
	$page.PageSheet.CellsU('PageWidth').FormulaU = "$pageWidth in"
	$page.PageSheet.CellsU('PageHeight').FormulaU = "$pageHeight in"
	# A white sheet pins the export to the page.
	Add-Shape 'rect' 'backdrop' 0 0 @{ FillForegnd = 'RGB(255,255,255)' } $pageWidth $pageHeight
	$boxes.Clear()

	$red = 'RGB(255,0,0)'
	$gold = 'RGB(255,200,0)'
	$blue = 'RGB(0,0,255)'
	$turn = @{ RotationXAngle = '30 deg'; RotationYAngle = '20 deg' }
	$far = Join-Cells $turn @{ RotationType = 4; Perspective = '100 deg' }
	$bevel = @{ BevelTopType = 2; BevelTopWidth = '0.12 in'; BevelTopHeight = '0.12 in' }

	# Pictures: only the lowest one of a pattern is drawn, over the whole region in a fill.
	$mixed = { param($own) Picture $own 0.9 0.95 0.4 0.4 @{ Angle = '30 deg' }; Box $own 0.7 1.3 1.4 1.4 $red }
	Add-Pattern 'picture' 4 { param($own) Picture $own 1 1 0.6 0.6 }
	Add-Pattern 'mixed' 4 $mixed
	Add-Pattern 'bright' 4 { param($own) Picture $own 1 1 0.6 0.6 @{ Brightness = '70%'; Transparency = '50%' } }
	Add-Pattern 'cropped' 4 { param($own) Picture $own 1 1 0.6 0.6 @{ ImgWidth = '1 in'; ImgHeight = '1 in'; ImgOffsetX = '-0.2 in' } }
	Add-Pattern 'picture centred' 4100 { param($own) Picture $own 1 1 0.9 0.6 }
	Add-Pattern 'picture stretched' 8196 { param($own) Picture $own 1 1 0.9 0.6 }
	$fills = 'picture', 'mixed', 'bright', 'cropped', 'picture centred', 'picture stretched'
	foreach ($i in 0..5) { Add-Shape 'rect' $fills[$i] (0.3 + 2 * $i) 9.3 @{ FillPattern = Use $fills[$i] } 1.7 1.4 }
	Add-Shape 'rect' 'picture flipped' 12.3 9.3 @{ FillPattern = Use 'picture'; FlipX = 'TRUE'; Angle = '20 deg' } 1.7 1.2

	# Classic gradients, each beside a small box so that the item is not the whole region.
	$classic = 25, 26, 31, 33, 35, 36, 37, 38, 39, 40
	foreach ($i in 0..9) {
		$kind = $classic[$i]
		Add-Pattern "gradient $kind" 4 { param($own) Box $own 0.8 0.8 1.4 1.2 $red @{ FillPattern = $kind; FillBkgnd = $gold }; Box $own 1.4 1.2 1.55 1.3 $blue }
		Add-Shape 'rect' "gradient $kind" (0.2 + 1.48 * $i) 7.7 @{ FillPattern = Use "gradient $kind" } 1.38 1.4
	}

	# Lines with arrowheads, which are not drawn but cut the line.
	foreach ($i in 0..9) {
		$head = (2, 4, 10, 13, 20, 22, 27, 30, 39, 42)[$i]
		Add-Pattern "head $head" 4 {
			param($own)
			Rule $own 0.2 0.7 1.2 0.7 $red @{ EndArrow = $head; EndArrowSize = 4 }
			Rule $own 0.2 0.3 1.2 0.3 $blue @{ BeginArrow = $head; BeginArrowSize = 3 }
			Box $own 0 0 1.4 1 $red @{ FillPattern = 0; LinePattern = 1; LineWeight = '0.005 in' }
		}
		Add-Shape 'rect' "head $head" (0.2 + 1.48 * $i) 6.5 @{ FillPattern = Use "head $head" } 1.4 1
	}

	# Several shapes on the page of a master: a repeat is not cut, but none starts before the box.
	Add-Pattern 'beyond' 4 { param($own) Box $own 0.3 0.3 0.5 0.5 $red; Box $own 0.7 0.6 1.1 0.9 $blue } 0.8 0.7
	Add-Shape 'rect' 'beyond' 0.3 4.8 @{ FillPattern = Use 'beyond' } 2 1.4
	Add-Pattern 'end' 2 $mixed
	Add-Pattern 'end round' 2 { param($own) Box $own 0.8 0.8 1.2 1.2 $red @{ FillPattern = 40; FillBkgnd = $gold } }
	Add-Shape 'line' 'end' 2.6 5 @{ EndArrow = Use 'end'; EndArrowSize = 5; LineWeight = '0.12 in' } 1.2 0.6
	Add-Shape 'line' 'end round' 4.6 5 @{ EndArrow = Use 'end round'; EndArrowSize = 5; LineWeight = '0.12 in' } 1.2 0.6
	foreach ($i in 0..3) {
		$name = "picture line $((1, 17, 33, 49)[$i])"
		Add-Pattern $name (1, 17, 33, 49)[$i] $mixed
		Add-Shape 'line' $name (6.8 + 2 * $i) 5 @{ LinePattern = Use $name; LineWeight = '0.4 in'; LineColor = 'RGB(0,100,0)' } 1.6 0.6
	}

	# The same on shapes in 3-D, where a round gradient does not repeat.
	$i = 0
	foreach ($name in 'picture', 'gradient 25', 'gradient 31', 'gradient 40', 'beyond') {
		Add-Shape 'rect' "$name turned" (0.4 + 1.45 * $i) 3 (Join-Cells $turn @{ FillPattern = Use $name }) 1.4 1.4
		Add-Shape 'rect' "$name far" (7.9 + 1.4 * $i) 3 (Join-Cells $far @{ FillPattern = Use $name }) 1.2 1.4
		$i++
	}
	Add-Pattern 'bent' 1 { param($own) Box $own 0.8 0.8 1.2 1.2 $red; Box $own 0.8 1 1 1.2 $blue }
	$bent = @{ LinePattern = Use 'bent'; LineWeight = '0.3 in'; FillForegnd = 'RGB(128,128,128)' }
	Add-Shape 'rect' 'bent turned' 0.5 0.5 (Join-Cells $turn $bent) 1.8 1.6
	Add-Shape 'rect' 'bent far' 3.2 0.5 (Join-Cells $far $bent) 1.8 1.6
	$tail = @{ EndArrow = Use 'end round'; EndArrowSize = 5; LineWeight = '0.12 in' }
	Add-Shape 'line' 'end turned' 6 0.8 (Join-Cells $turn $tail) 1.4 0.8
	Add-Shape 'rect' 'round beveled' 8.4 0.5 (Join-Cells $bevel @{ FillPattern = Use 'gradient 40' }) 1.6 1.6
	Add-Shape 'rect' 'picture beveled' 10.6 0.5 (Join-Cells $bevel @{ FillPattern = Use 'picture' }) 1.6 1.6

	$resolution = [ref]0; $across = [ref]0.0; $down = [ref]0.0; $units = [ref]0
	$app.Settings.GetRasterExportResolution($resolution, $across, $down, $units)
	try {
		$app.Settings.SetRasterExportResolution(3, $dpi, $dpi, 0)
		$page.Export("$base-visio.png")
	}
	finally { $app.Settings.SetRasterExportResolution($resolution.Value, $across.Value, $down.Value, $units.Value) }
	if (Test-Path -LiteralPath "$base.vsdx") { Remove-Item -LiteralPath "$base.vsdx" }
	$document.Creator = ''
	$null = $document.SaveAs("$base.vsdx")

	$bitmap = New-Object System.Drawing.Bitmap "$base-visio.png"
	try {
		$colors = [ordered]@{}
		foreach ($name in $boxes.Keys) {
			$x, $y, $w, $h = $boxes[$name]
			$places = [System.Collections.Generic.List[object]]::new()
			foreach ($i in 0..5) {
				foreach ($j in 0..5) {
					$at = @(($x - 0.05 + ($i + 0.5) / 6 * ($w + 0.1)), ($y - 0.05 + ($j + 0.5) / 6 * ($h + 0.1)))
					$px, $py = [int][math]::Floor($at[0] * $dpi), [int][math]::Floor(($pageHeight - $at[1]) * $dpi)
					$even = $true
					$own = $bitmap.GetPixel($px, $py)
					foreach ($dx in -4, 0, 4) {
						foreach ($dy in -4, 0, 4) {
							$near = $bitmap.GetPixel($px + $dx, $py + $dy)
							if ([math]::Max([math]::Max([math]::Abs($near.R - $own.R), [math]::Abs($near.G - $own.G)), [math]::Abs($near.B - $own.B)) -gt 12) { $even = $false }
						}
					}
					if ($even) { $places.Add(@([math]::Round($at[0], 3), [math]::Round($at[1], 3), [int]$own.R, [int]$own.G, [int]$own.B)) }
				}
			}
			$colors[$name] = [object[]]$places
		}
		# From where to where the lines with arrowheads are painted, in inches from the left of the pattern.
		$cuts = foreach ($name in @($boxes.Keys) -like 'head *') {
			$x, $y = $boxes[$name][0, 1]
			$ends = foreach ($rule in 0.7, 0.3) {
				$row = [int][math]::Floor(($pageHeight - $y - $rule) * $dpi)
				$painted = foreach ($column in [int][math]::Ceiling(($x + 0.05) * $dpi)..[int][math]::Floor(($x + 1.35) * $dpi)) {
					$own = $bitmap.GetPixel($column, $row)
					if ($own.G -lt 128) { ($column + 0.5) / $dpi - $x }
				}
				$range = $painted | Measure-Object -Minimum -Maximum
				[math]::Round($range.Minimum, 3), [math]::Round($range.Maximum, 3)
			}
			"`t`t`"$name`": [" + ($ends -join ', ') + ']'
		}
	}
	finally { $bitmap.Dispose() }
	$rows = foreach ($name in $colors.Keys) {
		"`t`t`"$name`": [" + ((@($colors[$name]) | ForEach-Object { '[' + ($_ -join ', ') + ']' }) -join ', ') + ']'
	}
	$text = "{`n`t`"producer`": `"Microsoft Visio $($app.Version) build $($app.Build)`",`n`t`"colors`": {`n" + ($rows -join ",`n") + "`n`t},`n`t`"cuts`": {`n" + ($cuts -join ",`n") + "`n`t}`n}`n"
	[System.IO.File]::WriteAllText("$base.json", $text, (New-Object System.Text.UTF8Encoding $false))
}
finally {
	if ($null -ne $document) { $document.Saved = $true; $document.Close() }
	$app.Quit()
	Remove-Item -LiteralPath $picture
}
