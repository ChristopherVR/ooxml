# Draw beveled, lit, deep and turned shapes in Visio, and record the color of its own PNG export at places
# of each shape where that is even. Writes solids-native.vsdx and .json, and solids-native-visio.png for
# the eye. Only output is measured.
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$directory = [System.IO.Path]::GetFullPath($OutputDirectory)
$null = New-Item -ItemType Directory -Force -Path $directory
$base = Join-Path $directory 'solids-native'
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
		'picture' { $page.Import($picture) }
		default { $page.DrawRectangle($X, $Y, $X + $W, $Y + $H) }
	}
	$shape.Name = $Name
	$own = @{ ShdwPattern = '0' }
	if ($Kind -eq 'picture') {
		$own += @{ PinX = "$($X + $W / 2) in"; PinY = "$($Y + $H / 2) in"; Width = "$W in"; Height = "$H in" }
	}
	else { $own += @{ FillForegnd = 'RGB(150,180,220)'; FillPattern = '1' } }
	if ($Kind -ne 'line' -and $Kind -ne 'picture') { $own['LinePattern'] = '0' }
	$own = Join-Cells $own $Cells
	foreach ($key in $own.Keys) { $shape.CellsU($key).FormulaForceU = [string]$own[$key] }
	$script:boxes[$Name] = @($X, $Y, $W, $H)
}
function Bevel([int]$Type, [string]$Size, [hashtable]$More = @{}) {
	return Join-Cells @{ BevelTopType = $Type; BevelTopWidth = $Size; BevelTopHeight = $Size } $More
}

$picture = Join-Path $directory 'checker.png'
$checker = New-Object System.Drawing.Bitmap 80, 80
foreach ($x in 0..79) {
	foreach ($y in 0..79) {
		$dark = ([math]::Floor($x / 20) + [math]::Floor($y / 20)) % 2
		$checker.SetPixel($x, $y, $(if ($dark) { [System.Drawing.Color]::FromArgb(30, 90, 160) } else { [System.Drawing.Color]::FromArgb(230, 240, 255) }))
	}
}
$checker.Save($picture)
$checker.Dispose()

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

	$turn = @{ RotationXAngle = '35 deg'; RotationYAngle = '20 deg' }
	$depth = @{ BevelDepthSize = '0.3 in'; BevelDepthColor = 'RGB(0,160,80)' }
	$contour = @{ BevelContourSize = '6 pt'; BevelContourColor = 'RGB(200,40,40)' }
	foreach ($type in 1..12) {
		$x = 0.2 + 1.23 * ($type - 1)
		Add-Shape 'rect' "bevel $type" $x 9.8 (Bevel $type '16 pt')
		Add-Shape 'rect' "turned $type" $x 8.5 (Bevel $type '16 pt' $turn)
	}
	foreach ($light in 1..15) {
		$x = 0.15 + 0.98 * ($light - 1)
		Add-Shape 'oval' "light $light" $x 7.5 (Bevel 1 '24 pt' @{ BevelLightingType = $light }) 0.85 0.85
		Add-Shape 'rect' "wall $light" $x 6.4 (Bevel 5 '4 pt' (Join-Cells $turn (Join-Cells $depth @{ BevelLightingType = $light }))) 0.7 0.85
	}
	foreach ($material in 1..11) {
		$x = 0.2 + 1.3 * ($material - 1)
		Add-Shape 'oval' "material $material" $x 5.2 (Bevel 1 '24 pt' @{ BevelMaterialType = $material })
	}
	$line = @{ LinePattern = '1'; LineWeight = '12 pt'; LineColor = 'RGB(200,60,40)' }
	Add-Shape 'rect' 'outline' 0.3 3.8 (Bevel 5 '5 pt' $line)
	Add-Shape 'rect' 'outline turned' 1.8 3.8 (Bevel 5 '5 pt' (Join-Cells $line $turn))
	Add-Shape 'line' 'line' 3.2 4.3 (Bevel 5 '4 pt' $line) 1.2 0
	Add-Shape 'line' 'arrow' 4.7 4.3 (Bevel 5 '4 pt' (Join-Cells $line @{ EndArrow = '4' })) 1.3 0
	Add-Shape 'rect' 'contour' 6.4 3.8 (Bevel 5 '8 pt' $contour)
	Add-Shape 'rect' 'contour deep' 7.9 3.8 (Bevel 5 '8 pt' (Join-Cells $contour (Join-Cells $turn $depth)))
	Add-Shape 'rect' 'depth alone' 9.4 3.8 (Join-Cells $turn $depth)
	Add-Shape 'rect' 'light alone' 10.9 3.8 @{ BevelLightingType = 5 }
	Add-Shape 'rect' 'back' 12.4 3.8 (Bevel 5 '8 pt' (Join-Cells $depth @{ RotationXAngle = '150 deg' }))
	Add-Shape 'rect' 'back flat' 13.7 3.8 (Bevel 5 '8 pt' @{ RotationXAngle = '150 deg' })

	$far = @{ RotationXAngle = '-40 deg'; RotationYAngle = '30 deg'; Perspective = '100 deg' }
	Add-Shape 'rect' 'perspective' 0.6 0.5 (Bevel 3 '8 pt' (Join-Cells $far $depth)) 2.6 2.4
	Add-Shape 'picture' 'picture' 4.2 0.5 $far 2.6 2.4
	Add-Shape 'rect' 'flipped' 7.6 1 (Bevel 5 '14 pt' (Join-Cells $turn @{ FlipX = 'TRUE'; Angle = '30 deg' })) 1.4 1.4
	Add-Shape 'rect' 'gradient' 9.6 1 (Bevel 1 '14 pt' @{ FillGradientEnabled = 'TRUE'; FillGradientDir = '0'; FillGradientAngle = '0 deg' }) 1.4 1.4
	Add-Shape 'rect' 'clear' 11.6 1 (Bevel 5 '14 pt' @{ FillForegndTrans = '50%' }) 1.4 1.4
	Add-Shape 'rect' 'wire frame' 13.4 1 (Bevel 5 '8 pt' (Join-Cells $turn (Join-Cells $depth @{ BevelMaterialType = 8 }))) 1.2 1.4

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
			# A line has no height. A solid reaches out of its box.
			if ($h -eq 0) { $y -= 0.15; $h = 0.3 }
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
	}
	finally { $bitmap.Dispose() }
	$rows = foreach ($name in $colors.Keys) {
		"`t`t`"$name`": [" + ((@($colors[$name]) | ForEach-Object { '[' + ($_ -join ', ') + ']' }) -join ', ') + ']'
	}
	$text = "{`n`t`"producer`": `"Microsoft Visio $($app.Version) build $($app.Build)`",`n`t`"colors`": {`n" + ($rows -join ",`n") + "`n`t}`n}`n"
	[System.IO.File]::WriteAllText("$base.json", $text, (New-Object System.Text.UTF8Encoding $false))
}
finally {
	if ($null -ne $document) { $document.Saved = $true; $document.Close() }
	$app.Quit()
	Remove-Item -LiteralPath $picture
}
