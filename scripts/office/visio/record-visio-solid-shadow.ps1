# Five drawings under each turn. A shadow falls behind the bevel and the depth of the shape.
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'visio-native-pixels.ps1')
$directory = [IO.Path]::GetFullPath($OutputDirectory)
$null = New-Item -ItemType Directory -Force -Path $directory
$base = Join-Path $directory 'solid-shadow-native'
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
$bitmap.Dispose()
$lights = @(0, 1, 1, 1, 1)
$effects = @(
	@{ RotationXAngle = '50 deg' },
	@{ RotationXAngle = '320 deg' },
	@{ RotationYAngle = '45 deg' },
	@{ RotationYAngle = '310 deg' },
	@{ RotationXAngle = '310 deg'; RotationYAngle = '325 deg'; RotationZAngle = '20 deg' },
	@{ RotationXAngle = '320 deg'; RotationYAngle = '25 deg'; Perspective = '65 deg' },
	@{ RotationXAngle = '140 deg' },
	@{ RotationXAngle = '40 deg' }
)

$app = New-Object -ComObject Visio.InvisibleApp
$document = $null
try {
	$app.AlertResponse = 7
	$app.EventsEnabled = 0
	$document = $app.Documents.Add('')
	$page = $document.Pages.Item(1)
	Set-Cells $page.PageSheet @{ PageWidth = '12.5 in'; PageHeight = '16 in' }
	Set-Cells ($page.DrawRectangle(0, 0, 12.5, 16)) @{ FillForegnd = 1; LinePattern = 0 }
	foreach ($i in 0..4) {
		foreach ($j in 0..7) {
			$picture = if ($i -eq 4 -or $j -ge 6) { $page.Import($file) } else { $page.DrawRectangle(0, 0, 1.5, 1) }
			$picture.NameU = "Picture $i $j"
			Set-Cells $picture @{
				PinX = "$(1.25 + 2.5 * $i) in"; PinY = "$(15 - 2 * $j) in"; Width = '1.5 in'
				Height = '1 in'; LinePattern = 0; BevelLightingType = $lights[$i]; FillForegnd = 'RGB(246,160,28)'
			}
			# The last two rows look at the same five pictures from opposite sides.
			if ($j -ge 6) {
				Set-Cells $picture @{ BevelLightingType = 7; FillPattern = 0 }
				if ($i -eq 2 -or $i -eq 4) { Set-Cells $picture @{ FillPattern = 1; FillForegnd = 'RGB(255,0,0)' } }
			}
			if (($j -lt 6 -and $i -ge 2) -or $i -ge 3) {
				Set-Cells $picture @{ BevelTopType = 5; BevelTopHeight = '9 pt'; BevelTopWidth = '9 pt' }
			}
			if ($i -eq 3 -or ($j -ge 6 -and $i -ge 1)) {
				Set-Cells $picture @{ BevelDepthSize = '14 pt'; BevelDepthColor = 'RGB(120,120,120)' }
			}
			Set-Cells $picture $effects[$j]
			Set-Cells $picture @{
				ShdwPattern = 1; ShdwForegnd = 'RGB(120,24,146)'; ShdwForegndTrans = '15%'
				ShapeShdwType = 1; ShapeShdwShow = 1; ShapeShdwBlur = '0 pt'
				ShapeShdwOffsetX = '0.2 in'; ShapeShdwOffsetY = '-0.19 in'
			}
		}
	}
	Export-VisioPagePng $app $page "$base.png" $dpi
	$document.SaveAs("$base.vsdx") | Out-Null
} finally {
	if ($document) { $document.Saved = $true; $document.Close() }
	$app.Quit()
}
