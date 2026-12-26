param(
	[Parameter(Mandatory = $true)][string]$OutputDirectory,
	[string]$Master = 'Angled connector'
)
# Records what Visio does with lines in a group where this editor refuses, or relies on the master's
# formulas alone:
#   bent-*      a Dynamic connector (right-angle or curved, with and without a label) in a group that
#               is turned or flipped and then ungrouped
#   stencil-*   a line master of the Connectors stencil in a group that is moved, resized, turned and
#               ungrouped
# Every step is one saved drawing, and evidence.json holds the cells Visio read back. The drawings
# embed Microsoft masters, so they are local evidence only and never committed. COM only: an
# invisible application, no keystrokes; it quits only the instance it starts.
$ErrorActionPreference = 'Stop'
if (Test-Path -LiteralPath $OutputDirectory) { throw 'Use a fresh output directory.' }
$out = (New-Item -ItemType Directory -Path $OutputDirectory).FullName
$app = New-Object -ComObject Visio.InvisibleApp
$app.AlertResponse = 7
$names = @('PinX', 'PinY', 'Width', 'Height', 'LocPinX', 'LocPinY', 'Angle', 'FlipX', 'FlipY',
	'BeginX', 'BeginY', 'EndX', 'EndY', 'TxtPinX', 'TxtPinY', 'TxtAngle', 'ShapeRouteStyle', 'ConLineRouteExt')
function Read-Line($line) {
	$cells = [ordered]@{}
	foreach ($name in $names) {
		if ($line.CellExistsU($name, 0)) {
			$cell = $line.CellsU($name)
			$cells[$name] = [ordered]@{ value = $cell.ResultIU; formula = $cell.FormulaU }
		}
	}
	# Geometry sections start at visSectionFirstComponent (10); row 0 holds the section's own cells.
	for ($s = 0; $s -lt $line.GeometryCount; $s++) {
		for ($r = 1; $r -lt $line.RowCount(10 + $s); $r++) {
			$row = [ordered]@{ type = $line.RowType(10 + $s, $r) }
			for ($c = 0; $c -lt $line.RowsCellCount(10 + $s, $r); $c++) {
				$cell = $line.CellsSRC(10 + $s, $r, $c)
				$row[$cell.Name] = [ordered]@{ value = $cell.ResultIU; formula = $cell.FormulaU }
			}
			$cells["Geometry$($s + 1).$r"] = $row
		}
	}
	return $cells
}
$evidence = [ordered]@{ application = 'Microsoft Visio'; version = $app.Version }
function Save-Step([string]$name, $line) {
	$doc.SaveAs((Join-Path $out "$name.vsdx")) | Out-Null
	$evidence[$name] = Read-Line $line
}
function Join-Shapes($shapes) {
	$selection = $page.CreateSelection(0, 256)
	foreach ($shape in $shapes) { $selection.Select($shape, 2) }
	return $selection.Group()
}
try {
	foreach ($route in @('right-angle', 'curved')) {
		foreach ($label in @('', 'label')) {
			foreach ($pose in @('angle', 'quarter', 'half', 'flip')) {
				$doc = $app.Documents.Add('')
				$page = $doc.Pages.Item(1)
				$a = $page.DrawRectangle(1, 2, 3, 3)
				$b = $page.DrawRectangle(5, 4, 7, 5)
				$a.AutoConnect($b, 0)
				$line = $page.Shapes.Item(3)
				$id = $line.ID
				if ($route -eq 'curved') { $line.CellsU('ConLineRouteExt').ResultIU = 2 }
				if ($label) { $line.Text = $label }
				$group = Join-Shapes @($a, $b, $line)
				$step = "bent-$route$(if ($label) { '-label' })-$pose"
				switch ($pose) {
					'angle' { $group.CellsU('Angle').ResultIU = 0.5 }
					'quarter' { $group.CellsU('Angle').ResultIU = [Math]::PI / 2 }
					'half' { $group.CellsU('Angle').ResultIU = [Math]::PI }
					'flip' { $group.CellsU('FlipX').FormulaU = '1' }
				}
				Save-Step "$step-1-grouped" ($page.Shapes.ItemFromID($id))
				$group.Ungroup()
				Save-Step "$step-2-ungrouped" ($page.Shapes.ItemFromID($id))
				$doc.Saved = $true
				$doc.Close()
			}
		}
	}
	$doc = $app.Documents.Add('')
	$connectors = $app.Documents.OpenEx('CONNEC_U.VSSX', 64 + 2)
	$page = $doc.Pages.Item(1)
	$a = $page.DrawRectangle(1, 5, 2, 6)
	$b = $page.DrawRectangle(6, 3, 7, 4)
	$line = $page.Drop($connectors.Masters.ItemU($Master), 4, 5)
	$id = $line.ID
	$line.CellsU('BeginX').GlueTo($a.CellsU('PinX'))
	Save-Step 'stencil-1-loose' $line
	$group = Join-Shapes @($a, $b, $line)
	Save-Step 'stencil-2-grouped' ($page.Shapes.ItemFromID($id))
	$group.CellsU('PinX').ResultIU = $group.CellsU('PinX').ResultIU + 1
	Save-Step 'stencil-3-moved' ($page.Shapes.ItemFromID($id))
	$group.CellsU('Width').ResultIU = $group.CellsU('Width').ResultIU * 1.5
	$group.CellsU('Height').ResultIU = $group.CellsU('Height').ResultIU * 2
	Save-Step 'stencil-4-sized' ($page.Shapes.ItemFromID($id))
	$group.CellsU('Angle').ResultIU = 0.5
	Save-Step 'stencil-5-turned' ($page.Shapes.ItemFromID($id))
	$group.Ungroup()
	Save-Step 'stencil-6-ungrouped' ($page.Shapes.ItemFromID($id))
	$evidence | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $out 'evidence.json') -Encoding utf8
	"Recorded in $out."
} finally {
	foreach ($d in @($app.Documents)) { $d.Saved = $true }
	$app.Quit()
}
