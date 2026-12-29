# Draw the materials that show another color on the walls of a depth than on the face, in several lights and turns,
# and shapes in 3-D with a glow and with soft edges, and record what Visio paints in its own PNG export: the
# color of the walls at even places, the opacity of the glows on a grid, and whether edges are soft. Writes
# solid-sides-native.vsdx and .json, and solid-sides-native-visio.png for the eye. Only output is measured.
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'visio-native-pixels.ps1')
$directory = [System.IO.Path]::GetFullPath($OutputDirectory)
$null = New-Item -ItemType Directory -Force -Path $directory
$base = Join-Path $directory 'solid-sides-native'
$dpi = 200
$pageWidth = 15
$pageHeight = 11
$step = 0.06
$boxes = [ordered]@{}

function Join-Cells([hashtable[]]$Parts) {
	$cells = @{}
	foreach ($part in $Parts) { foreach ($key in $part.Keys) { $cells[$key] = $part[$key] } }
	return $cells
}
function Set-Cells($Shape, [hashtable]$Cells) {
	foreach ($key in $Cells.Keys) { $Shape.CellsU($key).FormulaForceU = [string]$Cells[$key] }
}
function Add-Shape([string]$Name, [double]$X, [double]$Y, [double]$Size, [hashtable[]]$Parts) {
	$shape = $page.DrawRectangle($X, $Y, $X + $Size, $Y + $Size)
	$shape.Name = $Name
	Set-Cells $shape (Join-Cells (@(@{ ShdwPattern = '0'; LinePattern = '0'; FillPattern = '1' }) + $Parts))
	$script:boxes[$Name] = @($X, $Y, $Size)
	return $shape
}
function Turn([int]$X, [int]$Y, [hashtable]$More = @{}) {
	return Join-Cells @(@{ RotationXAngle = "$X deg"; RotationYAngle = "$Y deg" }, $More)
}

$app = New-Object -ComObject Visio.InvisibleApp
$document = $null
try {
	$app.AlertResponse = 7
	$app.EventsEnabled = 0
	$document = $app.Documents.Add('')
	$page = $document.Pages.Item(1)
	Set-Cells $page.PageSheet @{ PageWidth = "$pageWidth in"; PageHeight = "$pageHeight in" }
	Add-VisioFrame $page $pageWidth $pageHeight

	# A wall has the color of the depth, which is not that of the face.
	$plate = @{ FillForegnd = 'RGB(230,150,60)'; BevelTopType = '5'; BevelTopWidth = '6 pt'; BevelTopHeight = '6 pt'; BevelDepthSize = '30 pt'; BevelDepthColor = 'RGB(60,120,200)' }
	$views = [ordered]@{
		'left' = Turn -30 20
		'low' = Turn 30 -30 @{ BevelLightingType = '5' }
		'side' = Turn 60 0 @{ BevelLightingType = '3' }
		'warm' = Turn -40 -25 @{ BevelLightingType = '9' }
		'cold' = Turn 0 50 @{ BevelLightingType = '11' }
		'near' = Turn -40 30 @{ Perspective = '100 deg'; RotationType = '2' }
	}
	$index = 0
	foreach ($material in 4, 6, 9, 10, 11) {
		foreach ($view in $views.Keys) {
			$at = @((0.4 + 1.45 * ($index % 10)), (9.75 - 1.5 * [math]::Floor($index / 10)))
			$null = Add-Shape "wall $material $view" $at[0] $at[1] 0.8 @($plate, $views[$view], @{ BevelMaterialType = "$material" })
			$index++
		}
	}

	# Without shine nothing here has any green but the page.
	$blue = @{ FillForegnd = 'RGB(0,0,160)'; BevelMaterialType = '1' }
	$bevel = @{ BevelTopType = '5'; BevelTopWidth = '8 pt'; BevelTopHeight = '8 pt' }
	$depth = @{ BevelDepthSize = '20 pt'; BevelDepthColor = 'RGB(0,0,160)' }
	$turn = Turn -30 20
	$near = @{ Perspective = '90 deg'; RotationType = '2' }
	$light = @{ BevelLightingType = '5' }
	$kinds = [ordered]@{
		'flat' = @($turn)
		'bevel' = @($bevel, $turn)
		'depth' = @($bevel, $depth, $turn)
		'light' = @($depth, $turn, $light)
		'deep' = @($bevel, $depth, $turn, @{ BevelDepthSize = '40 pt' })
		'near' = @($bevel, $depth, $turn, $near)
		'near flat' = @($turn, $near)
		'member' = @($bevel, $depth)
	}
	$more = [ordered]@{
		'upright' = @($bevel)
		'upright depth' = @($bevel, $depth)
		'light flat' = @($turn, $light)
		'spun' = @($bevel, @{ RotationZAngle = '30 deg' })
		'lifted' = @($bevel, @{ DistanceFromGround = '0.2 in' })
		'camera' = @($bevel, $near)
	}
	foreach ($effect in 'glow', 'soft') {
		$cells = if ($effect -eq 'glow') { @{ GlowSize = '14 pt'; GlowColor = 'RGB(255,0,0)'; GlowColorTrans = '0%' } } else { @{ SoftEdgesSize = '8 pt' } }
		$x = 0.6
		$y = if ($effect -eq 'glow') { 4.7 } else { 2.7 }
		foreach ($kind in $kinds.Keys) {
			$shape = Add-Shape "$effect $kind" $x $y 1 (@($blue, $cells) + $kinds[$kind])
			if ($kind -eq 'member') {
				$selection = $page.CreateSelection(0)
				$selection.Select($shape, 2)
				$group = $selection.Group()
				$group.Name = "$effect group"
				Set-Cells $group $turn
			}
			$x += 1.8
		}
	}
	$x = 0.6
	foreach ($kind in $more.Keys) {
		$null = Add-Shape "soft $kind" $x 0.8 1 (@($blue, @{ SoftEdgesSize = '8 pt' }) + $more[$kind])
		$x += 1.8
	}

	Export-VisioPagePng $app $page "$base-visio.png" $dpi
	if (Test-Path -LiteralPath "$base.vsdx") { Remove-Item -LiteralPath "$base.vsdx" }
	$document.Creator = ''
	$null = $document.SaveAs("$base.vsdx")

	$image = Read-VisioPng "$base-visio.png" $dpi
	$pixel = {
		param([double]$X, [double]$Y, [int]$Right = 0, [int]$Down = 0)
		$column = [int][math]::Floor((Get-VisioPixelX $image $X)) + $Right
		$row = [int][math]::Floor((Get-VisioPixelY $image $Y)) + $Down
		$at = $row * $image.stride + 4 * $column
		, @([int]$image.bytes[$at + 2], [int]$image.bytes[$at + 1], [int]$image.bytes[$at])
	}
	$colors = foreach ($name in @($boxes.Keys) -like 'wall*') {
		$x, $y, $size = $boxes[$name]
		$places = foreach ($i in 0..9) {
			foreach ($j in 0..9) {
				$at = @(($x - 0.25 + ($i + 0.5) / 10 * ($size + 0.5)), ($y - 0.25 + ($j + 0.5) / 10 * ($size + 0.5)))
				$own = & $pixel $at[0] $at[1]
				$even = ($own | Measure-Object -Minimum).Minimum -lt 250
				foreach ($dx in -4, 0, 4) {
					foreach ($dy in -4, 0, 4) {
						$near = & $pixel $at[0] $at[1] $dx $dy
						foreach ($c in 0..2) { if ([math]::Abs($near[$c] - $own[$c]) -gt 12) { $even = $false } }
					}
				}
				if ($even) { '[' + ((@([math]::Round($at[0], 3), [math]::Round($at[1], 3)) + $own) -join ', ') + ']' }
			}
		}
		"`t`t`"$name`": [" + (@($places) -join ', ') + ']'
	}
	# Tenths of the opacity of the glow and the shape, from 0.3 in outside of the box, row by row from the top.
	$glows = foreach ($name in @($boxes.Keys) -like 'glow*') {
		$x, $y, $size = $boxes[$name]
		$grid = for ($top = $size + 0.3; $top -gt -0.301; $top -= $step) {
			-join $(for ($left = -0.3; $left -lt $size + 0.301; $left += $step) {
					[math]::Min(9, [math]::Floor(10 * (1 - (& $pixel ($x + $left) ($y + $top))[1] / 255)))
				})
		}
		"`t`t`"$name`": { `"at`": [$([math]::Round($x - 0.3, 3)), $([math]::Round($y + $size + 0.3, 3))], `"grid`": [" + (($grid | ForEach-Object { "`"$_`"" }) -join ', ') + '] }'
	}
	# The share of the places near a shape that are neither the page nor the shape: a crisp edge has few.
	$soft = foreach ($name in @($boxes.Keys) -like 'soft*') {
		$x, $y, $size = $boxes[$name]
		$between = 0
		foreach ($i in 0..79) {
			foreach ($j in 0..79) {
				$green = (& $pixel ($x - 0.2 + $i / 80 * ($size + 0.4)) ($y - 0.2 + $j / 80 * ($size + 0.4)))[1]
				if ($green -gt 25 -and $green -lt 230) { $between++ }
			}
		}
		"`t`t`"$name`": $([math]::Round($between / 6400, 3))"
	}
	$text = "{`n`t`"producer`": `"Microsoft Visio $($app.Version) build $($app.Build)`",`n`t`"step`": $step,`n`t`"colors`": {`n" + ($colors -join ",`n") + "`n`t},`n`t`"glows`": {`n" + ($glows -join ",`n") + "`n`t},`n`t`"soft`": {`n" + ($soft -join ",`n") + "`n`t}`n}`n"
	[System.IO.File]::WriteAllText("$base.json", $text, (New-Object System.Text.UTF8Encoding $false))
}
finally {
	if ($null -ne $document) { $document.Saved = $true; $document.Close() }
	$app.Quit()
}
