# Compare the centres of 3-D groups. All drawings are original. Only the PNG export is measured.
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$OutputDirectory, [switch]$Labels)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'visio-native-pixels.ps1')
$directory = [IO.Path]::GetFullPath($OutputDirectory)
$null = New-Item -ItemType Directory -Force -Path $directory
$base = Join-Path $directory 'scene-centre-native'
if ($Labels) { $base = Join-Path $directory 'scene-label-centre-native' }

function Set-Cells($Shape, [hashtable]$Cells) {
	foreach ($key in $Cells.Keys) { $Shape.CellsU($key).FormulaForceU = [string]$Cells[$key] }
}
function New-Panel($Page, [double]$X, [double]$Y, $Color, $Name) {
	$panel = $Page.DrawRectangle($X, $Y, $X + 0.85, $Y + 0.9)
	$panel.NameU = $Name
	Set-Cells $panel @{ LinePattern = 0; FillPattern = 1; FillForegnd = $Color; ShdwPattern = 0 }
	return $panel
}

$app = New-Object -ComObject Visio.InvisibleApp
$document = $null
try {
	$app.AlertResponse = 7
	$app.EventsEnabled = 0
	$document = $app.Documents.Add('')
	$document.Creator = ''
	$document.Company = ''
	$page = $document.Pages.Item(1)
	$height = if ($Labels) { 13.5 } else { 11.25 }
	Set-Cells $page.PageSheet @{ PageWidth = '12 in'; PageHeight = "$height in" }
	$page.Layers.Add('Hidden') | Out-Null
	$page.Layers.Item(1).CellsC(4).FormulaU = '0'
	$page.Layers.Item(1).CellsC(5).FormulaU = '0'
	# This keeps the exported area the size of the page.
	Set-Cells ($page.DrawRectangle(0, 0, 12, $height)) @{ FillForegnd = 1; LinePattern = 0 }
	$cases = @(
		'Three', 'Hidden', 'Empty',
		'Nested', 'Parallel', 'Moved',
		'Layer', 'Transparent', 'Short',
		'Label', 'Group label', 'Vertical',
		'Outline', 'Perspective label', 'Flipped'
	)
	if ($Labels) {
		$cases = @(
			'Child X', 'Group X', 'Both X',
			'Child Y', 'Group Y', 'Outer X',
			'Indent left', 'Indent right', 'Indent first',
			'RTL left', 'RTL right', 'Distributed',
			'Blank', 'Trailing', 'Own X',
			'Leading X', 'RTL trailing', 'Distributed letter'
		)
	}
	for ($i = 0; $i -lt $cases.Length; $i++) {
		$case = $cases[$i]
		$x = 0.3 + 4 * ($i % 3)
		$y = $height - 1.6 - 2.25 * [math]::Floor($i / 3)
		$a = New-Panel $page $x $y 'RGB(220,65,30)' "Red $case"
		$b = New-Panel $page ($x + 1.05) $y 'RGB(15,130,105)' "Green $case"
		$c = New-Panel $page ($x + 2.55) $y 'RGB(30,80,240)' "Blue $case"
		if ($case -eq 'Vertical') { Set-Cells $c @{ PinY = "$($y + 1.7) in" } }
		$panels = $page.CreateSelection(0)
		$panels.Select($a, 2)
		if ($case -eq 'Nested') {
			$pair = $page.CreateSelection(0)
			$pair.Select($b, 2)
			$pair.Select($c, 2)
			$inner = $pair.Group()
			$panels.Select($inner, 2)
		} else {
			$panels.Select($b, 2)
			$panels.Select($c, 2)
		}
		$group = $panels.Group()
		$group.NameU = $case
		# Change the members after grouping, leaving the saved group size unchanged.
		if ($Labels) {
			$c.Text = 'ONE'
			Set-Cells $c @{ FillPattern = 0; 'Para.HorzAlign' = 0 }
			Set-Cells $group @{ RotationZAngle = '180 deg' }
			switch ($case) {
				{ $_ -in @('Child X', 'Both X') } { Set-Cells $c @{ FlipX = 1 } }
				{ $_ -in @('Group X', 'Both X', 'Own X', 'Leading X') } { Set-Cells $group @{ FlipX = 1 } }
				'Child Y' { Set-Cells $c @{ PinY = '0.85 in'; VerticalAlign = 0; FlipY = 1 } }
				'Group Y' {
					Set-Cells $c @{ PinY = '0.05 in'; VerticalAlign = 2 }
					Set-Cells $group @{ FlipY = 1 }
				}
				'Outer X' {
					$empty = New-Panel $page $x $y 1 'Empty'
					Set-Cells $empty @{ FillPattern = 0 }
					$outer = $page.CreateSelection(0)
					$outer.Select($group, 2)
					$outer.Select($empty, 2)
					$hostGroup = $outer.Group()
					$group.NameU = 'Inner'
					$hostGroup.NameU = $case
					Set-Cells $hostGroup @{ FlipX = 1 }
				}
				'Indent left' { Set-Cells $c @{ 'Para.IndLeft' = '0.3 in' } }
				'Indent right' { Set-Cells $c @{ 'Para.IndRight' = '0.3 in'; 'Para.HorzAlign' = 2 } }
				'Indent first' { Set-Cells $c @{ 'Para.IndFirst' = '0.3 in' } }
				{ $_ -in @('RTL left', 'RTL trailing') } { Set-Cells $c @{ 'Para.Flags' = 1 } }
				'RTL right' { Set-Cells $c @{ 'Para.Flags' = 1; 'Para.HorzAlign' = 2 } }
				{ $_ -in @('Distributed', 'Distributed letter') } { Set-Cells $c @{ 'Para.HorzAlign' = 4 } }
				'Blank' { $c.Text = '   ' }
				{ $_ -in @('Trailing', 'RTL trailing') } { $c.Text = 'ONE   ' }
				'Leading X' { $c.Text = '   ONE' }
				'Distributed letter' { $c.Text = 'A' }
				'Own X' {
					$c.Text = ''
					$group.Text = 'ONE'
					Set-Cells $group @{ 'Para.HorzAlign' = 0; TxtWidth = '0.85 in'; TxtPinX = '2.975 in' }
				}
			}
			continue
		}
		$turn = @{ RotationXAngle = '60 deg'; Perspective = '65 deg' }
		switch ($case) {
			'Hidden' { Set-Cells $c @{ 'Geometry1.NoShow' = 1 } }
			'Empty' { $c.Text = 'ONE'; Set-Cells $c @{ FillPattern = 0; HideText = 1 } }
			'Nested' {
				Set-Cells $c @{ 'Geometry1.NoShow' = 1 }
				Set-Cells $inner @{ Angle = '20 deg'; RotationYAngle = '35 deg'; Perspective = '45 deg' }
			}
			'Parallel' {
				Set-Cells $c @{ 'Geometry1.NoFill' = 1; 'Geometry1.NoLine' = 1 }
				$turn = @{ RotationXAngle = '60 deg'; RotationYAngle = '30 deg'; RotationZAngle = '20 deg' }
			}
			'Moved' { Set-Cells $c @{ PinX = '2.45 in' }; Set-Cells $group @{ Angle = '10 deg' } }
			'Layer' { Set-Cells $c @{ LayerMember = '"0"' } }
			'Transparent' { Set-Cells $c @{ FillForegndTrans = '100%' } }
			'Short' { Set-Cells $c @{ 'Geometry1.X2' = '0.15 in'; 'Geometry1.X3' = '0.15 in' } }
			'Label' { $c.Text = 'ONE'; Set-Cells $c @{ FillPattern = 0; 'Para.HorzAlign' = 0 } }
			{ $_ -in @('Group label', 'Perspective label') } {
				Set-Cells $c @{ FillPattern = 0 }
				$group.Text = 'ONE'
				Set-Cells $group @{ TxtPinX = '2.4 in' }
				if ($case -eq 'Group label') { $turn = @{ RotationXAngle = '60 deg' } }
			}
			'Vertical' {
				Set-Cells $c @{ 'Geometry1.NoShow' = 1 }
				$turn = @{ RotationYAngle = '55 deg'; Perspective = '65 deg' }
			}
			'Outline' {
				Set-Cells $c @{ LinePattern = 1; FillPattern = 0; LineWeight = '0.125 in' }
				$turn = @{ RotationZAngle = '180 deg' }
			}
			'Flipped' {
				Set-Cells $c @{ 'Geometry1.NoShow' = 1 }
				Set-Cells $group @{ FlipY = 1 }
				$turn = @{ RotationXAngle = '305 deg'; RotationYAngle = '30 deg'; Perspective = '65 deg' }
			}
		}
		Set-Cells $group $turn
	}
	Export-VisioPagePng $app $page "$base.png" 144
	$document.SaveAs("$base.vsdx") | Out-Null
} finally {
	if ($document) { $document.Saved = $true; $document.Close() }
	$app.Quit()
}
