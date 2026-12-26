# Draw beveled shapes and turned groups in Visio, and measure Visio's own PNG export: the colour at
# points of each beveled shape, and the box and side heights of each panel of a turned group.
# Writes bevel-scene-native.vsdx, .json and -visio.png. Only output is measured.
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$directory = [System.IO.Path]::GetFullPath($OutputDirectory)
$null = New-Item -ItemType Directory -Force -Path $directory
$base = Join-Path $directory 'bevel-scene-native'
$dpi = 192
$pageWidth = 8
$pageHeight = 6
$light = '0'

function Add-Box($Page, [string]$Name, [double]$X, [double]$Y, [double]$W, [double]$H, [string]$Fill, [hashtable]$Cells, [string]$Kind = 'rectangle') {
	$shape = if ($Kind -eq 'oval') { $Page.DrawOval($X, $Y, $X + $W, $Y + $H) } else { $Page.DrawRectangle($X, $Y, $X + $W, $Y + $H) }
	$shape.Name = $Name
	$shape.CellsU('FillForegnd').FormulaForceU = $Fill
	$shape.CellsU('FillPattern').FormulaForceU = '1'
	$shape.CellsU('LinePattern').FormulaForceU = '0'
	$shape.CellsU('ShdwPattern').FormulaForceU = '0'
	foreach ($key in $Cells.Keys) { $shape.CellsU($key).FormulaForceU = [string]$Cells[$key] }
	return $shape
}
function Add-Group($Page, [string]$Name, $Members, [hashtable]$Cells) {
	$selection = $Page.CreateSelection(0)
	foreach ($member in $Members) { $selection.Select($member, 2) }
	$group = $selection.Group()
	$group.Name = $Name
	foreach ($key in $Cells.Keys) { $group.CellsU($key).FormulaForceU = [string]$Cells[$key] }
}
function Bevel([int]$Type, [string]$Size, [hashtable]$More = @{}) {
	$cells = @{ BevelTopType = $Type; BevelTopWidth = $Size; BevelTopHeight = $Size; BevelLightingType = $light }
	foreach ($key in $More.Keys) { $cells[$key] = $More[$key] }
	return $cells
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
	# A white sheet pins the export to the page.
	$null = Add-Box $page 'backdrop' 0 0 $pageWidth $pageHeight 'RGB(255,255,255)' @{}

	$blue = 'RGB(68,114,196)'
	$null = Add-Box $page 'cool slant' 0.25 4.5 1.5 1 $blue (Bevel 4 '6 pt')
	$null = Add-Box $page 'circle' 2.1 4.5 1.5 1 'RGB(112,173,71)' (Bevel 1 '12 pt') 'oval'
	$null = Add-Box $page 'angle' 3.95 4.5 1.5 1 $blue (Bevel 5 '14.4 pt')
	$null = Add-Box $page 'angle flipped' 5.8 4.5 1.5 1 $blue (Bevel 5 '14.4 pt' @{ FlipY = 'TRUE' })
	$null = Add-Box $page 'angle light' 0.25 3 1.5 1 $blue (Bevel 5 '14.4 pt' @{ BevelLightingType = 1; BevelLightingAngle = '90 deg' })
	$null = Add-Box $page 'light 5' 2.1 3 1.5 1 $blue (Bevel 5 '14.4 pt' @{ BevelLightingType = 5 })

	# Without a lighting type Visio ignores the angle.
	$null = Add-Box $page 'angle no light' 4 0.8 1.5 1 $blue (Bevel 5 '14.4 pt' @{ BevelLightingAngle = '90 deg' })

	# A turned group: its members turn with it as one scene, whatever their own rotation is.
	$panels = foreach ($i in 0..2) {
		$fill = @('RGB(255,0,0)', 'RGB(0,160,0)', 'RGB(0,0,255)')[$i]
		Add-Box $page "panel $i" (4 + 1.2 * $i) 2.9 1.05 1.2 $fill @{ RotationXAngle = '55 deg'; Perspective = '60 deg' }
	}
	Add-Group $page 'panels' $panels @{ RotationXAngle = '55 deg'; Perspective = '60 deg' }

	# Solids in a turned group: the nearer one is in front though it is drawn first.
	$solid = @{ BevelDepthSize = '0.5 in'; BevelDepthColor = 'RGB(255,192,0)' }
	$near = Add-Box $page 'near' 2.1 0.6 1.2 1.4 'RGB(255,0,255)' (Bevel 5 '0 pt' $solid)
	$far = Add-Box $page 'far' 1.2 0.4 1.6 1.8 'RGB(0,160,160)' (Bevel 5 '0 pt' $solid)
	$near.CellsU('DistanceFromGround').FormulaForceU = '1 in'
	Add-Group $page 'solids' @($near, $far) @{ RotationXAngle = '50 deg' }

	$app.Settings.SetRasterExportResolution(3, $dpi, $dpi, 0)
	$png = "$base-visio.png"
	$page.Export($png)
	$vsdx = "$base.vsdx"
	if (Test-Path -LiteralPath $vsdx) { Remove-Item -LiteralPath $vsdx }
	$null = $document.SaveAs($vsdx)

	$bitmap = New-Object System.Drawing.Bitmap $png
	try {
		$scale = $bitmap.Width / $pageWidth
		function Get-Colour([double]$X, [double]$Y) {
			$pixel = $bitmap.GetPixel([int][math]::Floor($X * $scale), [int][math]::Floor(($pageHeight - $Y) * $scale))
			return @([int]$pixel.R, [int]$pixel.G, [int]$pixel.B)
		}
		# The face, and the middle of each side's facet 0.1 in from the edge.
		$colours = [ordered]@{}
		foreach ($item in @(@('cool slant', 0.25, 4.5), @('circle', 2.1, 4.5), @('angle', 3.95, 4.5), @('angle flipped', 5.8, 4.5), @('angle light', 0.25, 3), @('light 5', 2.1, 3), @('angle no light', 4, 0.8))) {
			$name, $x, $y = $item
			$colours[$name] = [ordered]@{
				face = Get-Colour ($x + 0.75) ($y + 0.5)
				top = Get-Colour ($x + 0.75) ($y + 0.9)
				right = Get-Colour ($x + 1.4) ($y + 0.5)
				bottom = Get-Colour ($x + 0.75) ($y + 0.1)
				left = Get-Colour ($x + 0.1) ($y + 0.5)
			}
		}
		# The visible box of each flat colour, and its height at the left and right edge, in inches.
		$boxes = [ordered]@{}
		foreach ($item in @(@('panel 0', 255, 0, 0), @('panel 1', 0, 160, 0), @('panel 2', 0, 0, 255), @('near', 255, 0, 255), @('far', 0, 160, 160))) {
			$name, $r, $g, $b = $item
			$columns = @{}
			for ($px = 0; $px -lt $bitmap.Width; $px++) {
				for ($py = [int]($bitmap.Height * 0.25); $py -lt $bitmap.Height; $py++) {
					$pixel = $bitmap.GetPixel($px, $py)
					if ([math]::Abs($pixel.R - $r) + [math]::Abs($pixel.G - $g) + [math]::Abs($pixel.B - $b) -gt 24) { continue }
					if (-not $columns.ContainsKey($px)) { $columns[$px] = @($py, $py) } else { $columns[$px][1] = $py }
				}
			}
			$xs = @($columns.Keys | Sort-Object)
			$first = $columns[$xs[1]]
			$last = $columns[$xs[$xs.Count - 2]]
			$boxes[$name] = [ordered]@{
				left = [math]::Round($xs[0] / $scale, 3)
				right = [math]::Round(($xs[-1] + 1) / $scale, 3)
				leftHeight = [math]::Round(($first[1] - $first[0] + 1) / $scale, 3)
				rightHeight = [math]::Round(($last[1] - $last[0] + 1) / $scale, 3)
			}
		}
	}
	finally { $bitmap.Dispose() }
	$result = [ordered]@{
		schemaVersion = 1
		producer = [ordered]@{ application = 'Microsoft Visio'; version = $app.Version; build = $app.Build }
		colours = $colours
		boxes = $boxes
	}
	[System.IO.File]::WriteAllText("$base.json", ($result | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding $false))
}
finally {
	if ($null -ne $document) { $document.Saved = $true; $document.Close() }
	$app.Quit()
}
