# Turn three panels, three groups and three pictures in Visio 16 and record its raster export.
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'visio-native-pixels.ps1')
$directory = [IO.Path]::GetFullPath($OutputDirectory)
$null = New-Item -ItemType Directory -Force -Path $directory
$base = Join-Path $directory 'scene-rotation-native'

function Set-Cells($Shape, [hashtable]$Cells) {
	foreach ($key in $Cells.Keys) { $Shape.CellsU($key).FormulaForceU = [string]$Cells[$key] }
}

$picture = Join-Path $directory 'quarters.png'
$bitmap = [Drawing.Bitmap]::new(120, 80)
$graphics = [Drawing.Graphics]::FromImage($bitmap)
$graphics.Clear([Drawing.Color]::SteelBlue)
$graphics.FillRectangle([Drawing.Brushes]::Orange, 0, 0, 60, 40)
$graphics.FillRectangle([Drawing.Brushes]::MediumSeaGreen, 60, 40, 60, 40)
$graphics.Dispose()
$bitmap.Save($picture)
$bitmap.Dispose()

$app = New-Object -ComObject Visio.InvisibleApp
$document = $null
try {
	$app.AlertResponse = 7
	$app.EventsEnabled = 0
	$document = $app.Documents.Add('')
	$page = $document.Pages.Item(1)
	Set-Cells $page.PageSheet @{ PageWidth = '7.5 in'; PageHeight = '5.25 in' }
	# A white backdrop keeps the exported area the size of the page.
	Set-Cells ($page.DrawRectangle(0, 0, 7.5, 5.25)) @{ FillForegnd = 1; LinePattern = 0 }
	foreach ($i in 0..2) {
		$x = 1.25 + $i * 2.5
		$axis = @('X', 'Y', 'Z')[$i]
		$panel = $page.DrawRectangle(($x - 0.65), 4.025, ($x + 0.65), 4.725)
		$panel.NameU = "Turn $axis"
		$panel.Text = $axis
		Set-Cells $panel @{ LinePattern = 0; FillForegnd = 'RGB(75,175,215)'; Perspective = '70 deg' }
		$panel.CellsU("Rotation${axis}Angle").FormulaForceU = '305 deg'

		# Only the middle pair has both KeepTextFlat and a turn on the members themselves.
		$selection = $page.CreateSelection(0)
		foreach ($side in 0..1) {
			$at = $x - 0.57 + $side * 1.14
			$member = $page.DrawRectangle(($at - 0.5), 2.225, ($at + 0.5), 3.025)
			$member.Text = 'LABEL'
			Set-Cells $member @{
				LinePattern = 0; FillForegnd = 'RGB(140,210,244)'; 'Char.Size' = '11 pt'
				KeepTextFlat = [int]($i -ne 0)
			}
			if ($i -ne 2) { $member.CellsU('RotationXAngle').FormulaForceU = '25 deg' }
			$selection.Select($member, 2)
		}
		$group = $selection.Group()
		$group.NameU = "Pair $i"
		Set-Cells $group @{ RotationXAngle = '55 deg'; Perspective = '80 deg'; KeepTextFlat = [int]($i -ne 1) }

		$image = $page.Import($picture)
		$image.NameU = "Quarters $i"
		$image.Text = 'LABEL'
		Set-Cells $image @{
			PinX = "$x in"; PinY = '1 in'; Width = '1.5 in'; Height = '1 in'
			LinePattern = 0; RotationXAngle = '55 deg'; KeepTextFlat = [int]($i -ne 0)
			Brightness = '60%'; 'Char.Size' = '11 pt'
		}
		if ($i -ne 2) { $image.CellsU('Perspective').FormulaForceU = '70 deg' }
	}
	Export-VisioPagePng $app $page "$base.png" 144

	# Bars on the face of an extruded board. The caption's projected box can overlap the board.
	$page = $document.Pages.Add()
	Set-Cells $page.PageSheet @{ PageWidth = '10 in'; PageHeight = '3.2 in' }
	Set-Cells ($page.DrawRectangle(0, 0, 10, 3.2)) @{ FillForegnd = 'RGB(246,248,250)'; LinePattern = 0 }
	foreach ($i in 0..2) {
		$x = 1.8 + 3.2 * $i
		$selection = $page.CreateSelection(0)
		$ink = @('RGB(24,92,156)', 'RGB(0,137,134)', 'RGB(201,95,43)')[$i]
		$dark = @('RGB(26,63,99)', 'RGB(21,74,70)', 'RGB(124,46,26)')[$i]
		$board = $page.DrawRectangle(($x - 1.45), 0.73, ($x + 1.45), 2.93)
		Set-Cells $board @{
			FillForegnd = $ink; LinePattern = 0; BevelTopType = 5; BevelTopWidth = '5 pt'
			BevelTopHeight = '5 pt'; BevelDepthSize = '13 pt'; BevelDepthColor = $dark; BevelLightingType = 1
		}
		$selection.Select($board, 2)
		foreach ($k in 0..4) {
			$at = $x - 0.84 + 0.42 * $k
			$top = 1.16 + 0.26 * $i + 0.17 * $k + (($k + $i + 2) % 3) * 0.12
			$bar = $page.DrawRectangle(($at - 0.13), 1.03, ($at + 0.13), $top)
			Set-Cells $bar @{ LinePattern = 0; FillForegnd = 1; FillForegndTrans = "$((42 - 10 * $k))%" }
			$selection.Select($bar, 2)
		}
		$caption = $page.DrawRectangle(($x - 1.35), 0.1, ($x + 1.35), 0.55)
		$caption.Text = @('January', 'February', 'March')[$i]
		Set-Cells $caption @{
			LinePattern = 0; FillPattern = 0; RotationZAngle = '5 deg'; KeepTextFlat = 1
			'Char.Size' = '18 pt'; 'Char.Style' = 1; 'Char.Color' = $dark
		}
		$selection.Select($caption, 2)
		$group = $selection.Group()
		Set-Cells $group @{ RotationXAngle = @('305 deg', '325 deg', '340 deg')[$i]; Perspective = '60 deg' }
	}
	Export-VisioPagePng $app $page "$base-order.png" 144
	$document.SaveAs("$base.vsdx") | Out-Null
} finally {
	if ($document) { $document.Saved = $true; $document.Close() }
	$app.Quit()
}
