# Each group has two overlapping members, a blue picture and an orange panel.
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'visio-native-pixels.ps1')
$directory = [IO.Path]::GetFullPath($OutputDirectory)
$null = New-Item -ItemType Directory -Force -Path $directory
$base = Join-Path $directory 'scene-order-native'

function Set-Cells($Shape, [hashtable]$Cells) {
	foreach ($key in $Cells.Keys) { $Shape.CellsU($key).FormulaForceU = [string]$Cells[$key] }
}

$blue = Join-Path $directory 'blue.png'
$bitmap = [Drawing.Bitmap]::new(48, 32)
$graphics = [Drawing.Graphics]::FromImage($bitmap)
$graphics.Clear([Drawing.Color]::FromArgb(25, 87, 201))
$graphics.Dispose()
$bitmap.Save($blue)
$bitmap.Dispose()

$app = New-Object -ComObject Visio.InvisibleApp
$document = $null
try {
	$app.AlertResponse = 7
	$app.EventsEnabled = 0
	$document = $app.Documents.Add('')
	$document.Creator = ''
	$document.Company = ''
	$page = $document.Pages.Item(1)
	Set-Cells $page.PageSheet @{ PageWidth = '12 in'; PageHeight = '3 in' }
	Set-Cells ($page.DrawRectangle(0, 0, 12, 3)) @{ FillForegnd = 1; LinePattern = 0 }
	$cases = @('Bare', 'Hidden', 'Fill', 'Line', 'No paint', 'Solid panel')
	for ($i = 0; $i -lt 12; $i++) {
		$case = $cases[$i % 6]
		$x = 1 + 2 * ($i % 6)
		$y = if ($i -lt 6) { 2.25 } else { 0.75 }
		$image = $page.Import($blue)
		$image.NameU = "Image $i"
		Set-Cells $image @{
			PinX = "$x in"; PinY = "$y in"; Width = '1.5 in'; Height = '1 in'
			LinePattern = 0; BevelLightingType = 0
		}
		$panel = $page.DrawRectangle(($x - 0.75), ($y - 0.5), ($x + 0.75), ($y + 0.5))
		$panel.NameU = "Card $i"
		Set-Cells $panel @{ FillForegnd = 'RGB(234,85,20)'; FillPattern = 1; LinePattern = 0; ShdwPattern = 0 }
		# Raise the member that was drawn first. Reverse their roles in row two.
		if ($i -ge 6) { $image.BringToFront() }
		$selection = $page.CreateSelection(0)
		$selection.Select($image, 2)
		$selection.Select($panel, 2)
		$group = $selection.Group()
		$group.NameU = "$case $i"
		$raised = if ($i -lt 6) { $image } else { $panel }
		Set-Cells $raised @{ DistanceFromGround = '0.3 in' }
		$bevel = @{ BevelTopType = 5; BevelTopHeight = '9 pt'; BevelTopWidth = '9 pt' }
		Set-Cells $image $bevel
		switch ($case) {
			'Hidden' { Set-Cells $image @{ 'Geometry1.NoShow' = 1 } }
			'Fill' { Set-Cells $image @{ FillPattern = 1 } }
			'Line' { Set-Cells $image @{ LinePattern = 1; LineWeight = '2 pt' } }
			'No paint' {
				Set-Cells $image @{ FillPattern = 1; LinePattern = 1; 'Geometry1.NoFill' = 1; 'Geometry1.NoLine' = 1 }
			}
			'Solid panel' { Set-Cells $panel $bevel }
		}
		Set-Cells $group @{ RotationXAngle = '0.2 rad' }
	}
	Export-VisioPagePng $app $page "$base.png" 144
	$document.SaveAs("$base.vsdx") | Out-Null
} finally {
	if ($document) { $document.Saved = $true; $document.Close() }
	$app.Quit()
}
