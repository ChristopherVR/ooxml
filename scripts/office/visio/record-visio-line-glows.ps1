# Draw lines with every cap, dashes and arrowheads, and shapes turned in 3-D, all with a glow, and lines with soft
# edges, and record the opacity of the glow on a grid over each shape in the PNG export of Visio. Writes
# line-glows-native.vsdx and .json, and line-glows-native-visio.png and .pdf for the eye. Only output is measured.
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'visio-native-pixels.ps1')
$directory = [System.IO.Path]::GetFullPath($OutputDirectory)
$null = New-Item -ItemType Directory -Force -Path $directory
$base = Join-Path $directory 'line-glows-native'
$dpi = 200
$pageWidth = 12.6
$pageHeight = 13
$step = 0.06
$boxes = [ordered]@{}

function Set-Cells($Shape, [hashtable]$Cells) {
	foreach ($key in $Cells.Keys) { $Shape.CellsU($key).FormulaForceU = [string]$Cells[$key] }
}
# An outline of moves and lines, X and Y in inches from its place.
function Add-Outline([string]$Name, [double]$X, [double]$Y, [string[]]$Rows, [hashtable]$Cells, [bool]$Fill = $false) {
	$shape = $page.DrawRectangle($X, $Y, $X + 1.6, $Y + 0.8)
	$shape.Name = $Name
	Set-Cells $shape @{ FillForegnd = 'RGB(0,0,160)'; FillPattern = $(if ($Fill) { '1' } else { '0' }); LineColor = 'RGB(0,0,160)'; LineWeight = '0.12 in'; ShdwPattern = '0' }
	$shape.DeleteSection(10)
	$null = $shape.AddSection(10)
	$null = $shape.AddRow(10, 0, 137)
	if (-not $Fill) { $shape.CellsSRC(10, 0, 0).FormulaForceU = '1' }
	$index = 1
	foreach ($row in $Rows) {
		$parts = $row -split ' '
		$null = $shape.AddRow(10, $index, $(if ($parts[0] -eq 'M') { 138 } else { 139 }))
		$shape.CellsSRC(10, $index, 0).FormulaForceU = $parts[1]
		$shape.CellsSRC(10, $index, 1).FormulaForceU = $parts[2]
		$index++
	}
	Set-Cells $shape $Cells
	$script:boxes[$Name] = @($X, $Y, 1.6, 0.8)
}
$glow = @{ GlowSize = '12 pt'; GlowColor = 'RGB(255,0,0)'; GlowColorTrans = '0%' }
$bent = 'M 0 0', 'L .8 .7', 'L 1.6 0'
$caps = 'round', 'flat', 'extended'

$app = New-Object -ComObject Visio.InvisibleApp
$document = $null
try {
	$app.AlertResponse = 7
	$app.EventsEnabled = 0
	$document = $app.Documents.Add('')
	$page = $document.Pages.Item(1)
	Set-Cells $page.PageSheet @{ PageWidth = "$pageWidth in"; PageHeight = "$pageHeight in" }
	Add-VisioFrame $page $pageWidth $pageHeight
	$y = 11.8
	foreach ($pattern in 1, 2, 4, 3) {
		foreach ($cap in 0..2) {
			$cells = $glow + @{ LineCap = "$cap"; LinePattern = "$pattern" }
			Add-Outline "$($caps[$cap]) $pattern" (0.4 + 4.1 * $cap) $y @('M 0 .4', 'L 1.6 .4') $cells
			$arrows = if ($pattern -eq 1) { @{ EndArrow = '4' } } elseif ($pattern -eq 2) { @{ BeginArrow = '4'; EndArrow = '13' } } else { @{} }
			Add-Outline "bent $($caps[$cap]) $pattern" (2.4 + 4.1 * $cap) $y $bent ($cells + $arrows)
		}
		$y -= 1.4
	}
	$arrows = @{ LineCap = '1'; BeginArrow = '4'; EndArrow = '4' }
	$stray = [ordered]@{
		'move after'     = 'M 0 0', 'L .8 .7', 'L 1.4 0', 'M 1.6 .7'
		'move before'    = 'M 0 .7', 'M .2 0', 'L .8 .7', 'L 1.6 0'
	}
	foreach ($effect in 'glow', 'soft') {
		$x = 0.4
		$cells = $arrows + $(if ($effect -eq 'glow') { $glow } else { @{ SoftEdgesSize = '2 pt' } })
		foreach ($name in $stray.Keys) { Add-Outline "$effect $name" $x $y $stray[$name] $cells; $x += 2 }
		if ($effect -eq 'glow') {
			Add-Outline 'open area' $x $y $bent ($glow + @{ LineCap = '1' }) $true; $x += 2
			Add-Outline 'dashed area' $x $y @('M 0 0', 'L 1.6 0', 'L 1.6 .8', 'L 0 .8', 'L 0 0') ($glow + @{ LineCap = '1'; LinePattern = '2' }) $true
		}
		else {
			foreach ($cap in 0..2) { Add-Outline "soft $($caps[$cap])" $x $y $bent @{ LineCap = "$cap"; LinePattern = '2'; EndArrow = '4'; SoftEdgesSize = '2 pt' }; $x += 2 }
		}
		$y -= 1.4
	}
	$y -= 0.4
	foreach ($line in 0, 1) {
		$x = 0.6
		foreach ($turn in @(0, 0), @(40, 0), @(60, 0), @(0, 60), @(50, 40)) {
			$name = "turned $($turn[0]) $($turn[1])" + $(if ($line) { ' line' })
			$shape = $page.DrawRectangle($x, $y, $x + 1.4, $y + 1.4)
			$shape.Name = $name
			Set-Cells $shape $glow
			Set-Cells $shape @{ GlowSize = '18 pt'; FillForegnd = 'RGB(0,0,160)'; FillPattern = '1'; LinePattern = "$line"; LineColor = 'RGB(0,0,160)'; LineWeight = '0.05 in'; ShdwPattern = '0'; RotationXAngle = "$($turn[0]) deg"; RotationYAngle = "$($turn[1]) deg"; RotationType = '2'; Perspective = '60 deg' }
			$boxes[$name] = @($x, $y, 1.4, 1.4)
			$x += 2.4
		}
		$y -= 2.1
	}
	Export-VisioPagePng $app $page "$base-visio.png" $dpi
	$document.ExportAsFixedFormat(1, "$base-visio.pdf", 1, 0)
	if (Test-Path -LiteralPath "$base.vsdx") { Remove-Item -LiteralPath "$base.vsdx" }
	$document.Creator = ''
	$null = $document.SaveAs("$base.vsdx")

	# Tenths of the opacity from 0.24 in outside of the box, row by row from the top. Glow and shape have no green.
	$image = Read-VisioPng "$base-visio.png" $dpi
	$channel = { param($name) if ($name -like 'soft*') { 2 } else { 1 } }
	$rows = foreach ($name in $boxes.Keys) {
		$x, $y, $width, $height = $boxes[$name]
		$offset = & $channel $name
		$grid = for ($top = $height + 0.24; $top -gt -0.241; $top -= $step) {
			$row = [int][math]::Floor((Get-VisioPixelY $image ($y + $top)))
			-join $(for ($left = -0.24; $left -lt $width + 0.241; $left += $step) {
					$column = [int][math]::Floor((Get-VisioPixelX $image ($x + $left)))
					[math]::Min(9, [math]::Floor(10 * (1 - $image.bytes[$row * $image.stride + 4 * $column + $offset] / 255)))
				})
		}
		"`t`t`"$name`": { `"at`": [$([math]::Round($x - 0.24, 3)), $([math]::Round($y + $height + 0.24, 3))], `"grid`": [" + (($grid | ForEach-Object { "`"$_`"" }) -join ', ') + '] }'
	}
	$text = "{`n`t`"producer`": `"Microsoft Visio $($app.Version) build $($app.Build)`",`n`t`"step`": $step,`n`t`"shapes`": {`n" + ($rows -join ",`n") + "`n`t}`n}`n"
	[System.IO.File]::WriteAllText("$base.json", $text, (New-Object System.Text.UTF8Encoding $false))
}
finally {
	if ($null -ne $document) { $document.Saved = $true; $document.Close() }
	$app.Quit()
}
