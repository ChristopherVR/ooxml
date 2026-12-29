# A picture with the same colours under several lights on its own, turned and on a bevel.
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'visio-native-pixels.ps1')
$directory = [IO.Path]::GetFullPath($OutputDirectory)
$null = New-Item -ItemType Directory -Force -Path $directory
$base = Join-Path $directory 'picture-light-native'
$dpi = 144

function Set-Cells($Shape, [hashtable]$Cells) {
	foreach ($key in $Cells.Keys) { $Shape.CellsU($key).FormulaForceU = [string]$Cells[$key] }
}

$file = Join-Path $directory 'swatches.png'
$bitmap = [Drawing.Bitmap]::new(128, 96)
$graphics = [Drawing.Graphics]::FromImage($bitmap)
$graphics.Clear([Drawing.Color]::FromArgb(90, 112, 143))
$graphics.FillRectangle([Drawing.Brushes]::Orange, 0, 0, 64, 48)
$graphics.FillRectangle([Drawing.Brushes]::MediumSeaGreen, 64, 48, 64, 48)
$graphics.Dispose()
$bitmap.Save($file)
$jpeg = Join-Path $directory 'swatches.jpg'
$bitmap.Save($jpeg, [Drawing.Imaging.ImageFormat]::Jpeg)
$gif = Join-Path $directory 'swatches.gif'
# Colours present in the GIF palette keep the swatches solid.
$graphics = [Drawing.Graphics]::FromImage($bitmap)
$graphics.Clear([Drawing.Color]::FromArgb(102, 85, 153))
foreach ($rgb in @(@(255, 170, 0, 0, 0), @(51, 170, 102, 64, 48))) {
	$brush = [Drawing.SolidBrush]::new([Drawing.Color]::FromArgb($rgb[0], $rgb[1], $rgb[2]))
	$graphics.FillRectangle($brush, $rgb[3], $rgb[4], 64, 48)
	$brush.Dispose()
}
$graphics.Dispose()
$bitmap.Save($gif, [Drawing.Imaging.ImageFormat]::Gif)
$cut = Join-Path $directory 'clear.png'
$bitmap.MakeTransparent([Drawing.Color]::FromArgb(255, 170, 0))
$bitmap.Save($cut)
$bitmap.Dispose()
$beveled = @($file, $jpeg, $gif, $cut, $file)
$lights = @(0, 4, 7, 10, 12)
$effects = @(
	@{},
	@{ RotationXAngle = '50 deg'; Perspective = '35 deg'; Brightness = '60%' },
	@{ RotationXAngle = '320 deg'; Contrast = '62%'; Gamma = '1.35' },
	@{ Transparency = '30%'; Brightness = '68%' },
	@{ BevelTopType = 5; BevelTopHeight = '9 pt'; BevelTopWidth = '9 pt' },
	@{ BevelTopType = 5; BevelTopHeight = '9 pt'; BevelTopWidth = '9 pt'; RotationXAngle = '50 deg' },
	@{ BevelMaterialType = 8 }
)

$app = New-Object -ComObject Visio.InvisibleApp
$document = $null
try {
	$app.AlertResponse = 7
	$app.EventsEnabled = 0
	$document = $app.Documents.Add('')
	$page = $document.Pages.Item(1)
	Set-Cells $page.PageSheet @{ PageWidth = '10 in'; PageHeight = '10.5 in' }
	Set-Cells ($page.DrawRectangle(0, 0, 10, 10.5)) @{ FillForegnd = 1; LinePattern = 0 }
	foreach ($i in 0..4) {
		foreach ($j in 0..6) {
			$source = if ($j -lt 4) { $file } else { $beveled[$i] }
			$picture = $page.Import($source)
			$picture.NameU = "Picture $i $j"
			Set-Cells $picture @{
				PinX = "$(1 + 2 * $i) in"; PinY = "$(9.75 - 1.5 * $j) in"; Width = '1.5 in'
				Height = '1 in'; LinePattern = 0; BevelLightingType = $lights[$i]
			}
			Set-Cells $picture $effects[$j]
			if ($i -eq 0 -and $j -ge 5) {
				Set-Cells $picture @{ 'Geometry1.NoShow' = 1 }
			}
			if ($j -eq 4 -and $i -in 0, 3) {
				Set-Cells $picture @{ LinePattern = 1; LineWeight = '7 pt'; LineColor = 'RGB(180,24,50)' }
			}
			if ($j -eq 6 -and $i -ge 2) {
				Set-Cells $picture @{ RotationXAngle = '55 deg'; BevelTopType = 5; BevelTopHeight = '9 pt'; BevelTopWidth = '9 pt' }
			}
			if ($i -eq 4 -and $j -ge 4) {
				Set-Cells $picture @{ ImgOffsetX = '-0.7 in'; ImgOffsetY = '-0.2 in'; ImgWidth = '2.2 in'; ImgHeight = '1.5 in' }
			}
		}
	}
	Export-VisioPagePng $app $page "$base.png" $dpi
	# A picture beside a shape of the same grey. Half intensity measures the diffuse multiplier.
	$grey = Join-Path $directory 'grey.png'
	$bitmap = [Drawing.Bitmap]::new(32, 32)
	$graphics = [Drawing.Graphics]::FromImage($bitmap)
	$graphics.Clear([Drawing.Color]::FromArgb(128, 128, 128))
	$graphics.Dispose()
	$bitmap.Save($grey)
	$bitmap.Dispose()
	$page = $document.Pages.Add()
	Set-Cells $page.PageSheet @{ PageWidth = '10 in'; PageHeight = '6 in' }
	Set-Cells ($page.DrawRectangle(0, 0, 10, 6)) @{ FillForegnd = 1; LinePattern = 0 }
	foreach ($i in 0..14) {
		$x = 1 + 2 * ($i % 5)
		$top = 6 - 2 * [Math]::Floor($i / 5)
		foreach ($side in 0, 1) {
			$y = $top - 0.5 - $side
			$tile = $page.DrawRectangle(($x - 0.9), ($y - 0.4), ($x - 0.1), ($y + 0.4))
			Set-Cells $tile @{ FillForegnd = 'RGB(128,128,128)'; FillPattern = 1 }
			$sample = $page.Import($grey)
			Set-Cells $sample @{ Width = '0.8 in'; Height = '0.8 in'; PinX = "$($x + 0.5) in"; PinY = "$y in" }
			foreach ($shape in $tile, $sample) {
				Set-Cells $shape @{ LinePattern = 0; BevelLightingType = ($i + 1) }
				if ($side) { Set-Cells $shape @{ RotationXAngle = '140 deg' } }
			}
		}
	}
	Export-VisioPagePng $app $page "$base-faces.png" 96
	# Every input level at maximum contrast. Rows run from black at top left to white at bottom right.
	$ramp = Join-Path $directory 'levels.png'
	$bitmap = [Drawing.Bitmap]::new(256, 256)
	$graphics = [Drawing.Graphics]::FromImage($bitmap)
	foreach ($v in 0..255) {
		$brush = [Drawing.SolidBrush]::new([Drawing.Color]::FromArgb($v, $v, $v))
		$graphics.FillRectangle($brush, 16 * ($v % 16), 16 * [Math]::Floor($v / 16), 16, 16)
		$brush.Dispose()
	}
	$graphics.Dispose()
	$bitmap.Save($ramp)
	$bitmap.Dispose()
	$page = $document.Pages.Add()
	Set-Cells $page.PageSheet @{ PageWidth = '8 in'; PageHeight = '4 in' }
	$brightness = @(0, 0.03, 0.2, 0.5, 0.55, 0.9, 0.999, 1)
	foreach ($i in 0..7) {
		$sample = $page.Import($ramp)
		Set-Cells $sample @{
			Width = '2 in'; Height = '2 in'; PinX = "$(1 + 2 * ($i % 4)) in"; PinY = "$(3 - 2 * [Math]::Floor($i / 4)) in"
			LinePattern = 0; Brightness = $brightness[$i]; Contrast = 1; Gamma = 4
		}
	}
	Export-VisioPagePng $app $page "$base-levels.png" 96
	$document.SaveAs("$base.vsdx") | Out-Null
} finally {
	if ($document) { $document.Saved = $true; $document.Close() }
	$app.Quit()
}
