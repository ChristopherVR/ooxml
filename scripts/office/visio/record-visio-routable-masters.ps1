param([Parameter(Mandatory = $true)][string]$OutputDirectory)
# Records what native Visio 16 writes for connectors dropped from masters of a drawing's own that are
# routable (ObjType 2) but not built like the Dynamic connector: further paths, constants, arcs, guarded
# cells, text pins. Each is glued to two rectangles, then one rectangle moves and the route becomes curved.
# routable-masters.json holds formulas and values only, asserted in
# src/core/visio/edit-stencil-routable.test.ts. COM only: an invisible application of its own.
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $OutputDirectory | Out-Null
$out = (Resolve-Path $OutputDirectory).Path
$app = New-Object -ComObject Visio.InvisibleApp
$app.AlertResponse = 7
$names = 'PinX', 'PinY', 'Width', 'Height', 'LocPinX', 'LocPinY', 'Angle', 'FlipX', 'FlipY', 'BeginX', 'BeginY', 'EndX', 'EndY', 'TxtPinX', 'TxtPinY'

function Round6($value) { [Math]::Round($value, 6) + 0 }
# A plain number for a constant, value and formula for the rest.
function Get-Value($cell) {
	if ($cell.FormulaU -match '^-?[\d.]+(e-?\d+)?( in| deg)?$') { return (Round6 $cell.ResultIU) }
	return , @((Round6 $cell.ResultIU), $cell.FormulaU)
}
function Get-State($shape) {
	$cells = [ordered]@{}
	foreach ($name in $names) { $cells[$name] = Get-Value $shape.CellsU($name) }
	$paths = @()
	for ($path = 0; $path -lt $shape.GeometryCount; $path++) {
		$rows = @()
		for ($row = 1; $row -lt $shape.RowCount(10 + $path); $row++) {
			$type = $shape.RowType(10 + $path, $row)
			$count = if ($type -eq 195) { 7 } elseif ($type -eq 140) { 3 } else { 2 }
			$values = @(); for ($i = 0; $i -lt $count; $i++) { $values += , (Get-Value $shape.CellsSRC(10 + $path, $row, $i)) }
			$rows += , [ordered]@{ type = $type; cells = $values }
		}
		$paths += , $rows
	}
	[ordered]@{ cells = $cells; paths = $paths }
}
function Set-Path($shape, [int]$path, $rows) {
	while ($shape.GeometryCount -le $path) { $new = $shape.AddSection(10 + $shape.GeometryCount); [void]$shape.AddRow($new, 0, 137) }
	for ($i = $shape.RowCount(10 + $path) - 1; $i -ge 1; $i--) { $shape.DeleteRow(10 + $path, $i) }
	$index = 1
	foreach ($row in $rows) {
		$tag = if ($index -eq 1) { 138 } elseif ($row.Count -gt 2) { 140 } else { 139 }
		[void]$shape.AddRow(10 + $path, $index, $tag)
		for ($i = 0; $i -lt $row.Count; $i++) { $shape.CellsSRC(10 + $path, $index, $i).FormulaForceU = $row[$i] }
		$index++
	}
	$shape.CellsSRC(10 + $path, 0, 0).FormulaU = 'TRUE'
}
$beside = @(@('0', 'Height*0.5+0.1 in'), @('Width', 'Height*0.5+0.1 in'))
$cases = @(
	@{ name = 'one path'; paths = @() }
	@{ name = 'one path, no text'; paths = @(); text = '' }
	@{ name = 'second path by formula'; paths = @(, $beside) }
	@{ name = 'second path by formula, no text'; paths = @(, $beside); text = '' }
	@{ name = 'second path by formula, points'; paths = @(, $beside); points = $true }
	@{ name = 'second path of constants'; paths = @(, @(@('0.1 in', '0.2 in'), @('0.4 in', '0.3 in'))) }
	@{ name = 'three paths'; paths = @(@(@('Width*0.4', 'Height*0.5'), @('Width*0.6', 'Height*0.5+0.1 in')), @(@('Width-0.1 in', 'Height'), @('Width', 'Height'), @('Width', 'Height-0.1 in'))) }
	@{ name = 'second path from the first'; paths = @(, @(@('Geometry1.X2', 'Geometry1.Y2'), @('Geometry1.X2+0.2 in', 'Geometry1.Y2'))) }
	@{ name = 'first path of constants'; first = @(@('0 in', '0 in'), @('0.5 in', '0.3 in'), @('0.7 in', '0.1 in')); paths = @(, $beside) }
	@{ name = 'first path guarded'; first = @(@('GUARD(Width*0)', 'GUARD(0 in)'), @('GUARD(Width)', 'GUARD(0 in)')); paths = @(, $beside) }
	@{ name = 'first path an arc'; first = @(@('Width*0', 'Height*0'), @('Width*1', 'Height*0', '0.2 in')); paths = @(, $beside) }
	@{ name = 'pin from the begin'; cells = @{ PinX = 'GUARD(BeginX+Width/2)'; PinY = 'GUARD(BeginY+Height/2)' }; paths = @(, $beside) }
	@{ name = 'turned box'; cells = @{ Angle = 'GUARD(ATAN2(EndY-BeginY,EndX-BeginX))' }; paths = @(, $beside) }
	@{ name = 'text pin by formula'; cells = @{ TxtPinX = 'Width*0.3'; TxtPinY = 'Height*0.3' }; paths = @(, $beside) }
	@{ name = 'text pin guarded'; cells = @{ TxtPinX = 'GUARD(Width*0.3)'; TxtPinY = 'GUARD(Height*0.3)' }; paths = @(, $beside) }
)
try {
	$doc = $app.Documents.Add('')
	$results = @()
	foreach ($case in $cases) {
		$draft = $doc.Pages.Add()
		$line = $draft.DrawLine(1, 1, 2, 2)
		$line.CellsU('ObjType').FormulaU = '2'
		if ($case.cells) { foreach ($name in $case.cells.Keys) { $line.CellsU($name).FormulaForceU = $case.cells[$name] } }
		if ($case.first) { Set-Path $line 0 $case.first }
		for ($i = 0; $i -lt $case.paths.Count; $i++) { Set-Path $line ($i + 1) $case.paths[$i] }
		$master = $doc.Masters.Add()
		[void]$master.Drop($line, 0, 0)
		$page = $doc.Pages.Add()
		$page.PageSheet.CellsU('PageWidth').ResultIU = 20
		$page.PageSheet.CellsU('PageHeight').ResultIU = 20
		$a = $page.DrawRectangle(2.5, 4.5, 3.5, 5.5)
		$b = $page.DrawRectangle(8.5, 2.5, 9.5, 3.5)
		if ($case.points) {
			foreach ($shape in $a, $b) {
				foreach ($point in @('Width*0.5', '0'), @('Width', 'Height*0.5'), @('Width*0.5', 'Height'), @('0', 'Height*0.5')) {
					$row = $shape.AddRow(7, -2, 153)
					$shape.CellsSRC(7, $row, 0).FormulaU = $point[0]; $shape.CellsSRC(7, $row, 1).FormulaU = $point[1]
				}
			}
		}
		$c = $page.Drop($master, 5, 8)
		if ($case.text -ne '') { $c.Text = 'ab' }
		$definition = Get-State $master.Shapes.Item(1)
		$steps = @()
		if ($case.points) { $c.CellsU('BeginX').GlueTo($a.CellsSRC(7, 1, 0)); $c.CellsU('EndX').GlueTo($b.CellsSRC(7, 3, 0)) }
		else { $c.CellsU('BeginX').GlueTo($a.CellsU('PinX')); $c.CellsU('EndX').GlueTo($b.CellsU('PinX')) }
		$steps += [ordered]@{ step = 'glued'; state = Get-State $c }
		foreach ($to in @(9, 9), @(9, 5), @(3, 9), @(8, 10)) {
			$b.CellsU('PinX').ResultIU = $to[0]; $b.CellsU('PinY').ResultIU = $to[1]
			$steps += [ordered]@{ step = 'moved'; to = $to; state = Get-State $c }
		}
		$c.CellsU('ConLineRouteExt').FormulaU = '2'
		$steps += [ordered]@{ step = 'curved'; state = Get-State $c }
		foreach ($to in @(9, 5), @(9, 2)) {
			$b.CellsU('PinX').ResultIU = $to[0]; $b.CellsU('PinY').ResultIU = $to[1]
			$steps += [ordered]@{ step = 'moved'; to = $to; state = Get-State $c }
		}
		$results += [ordered]@{ name = $case.name; points = [bool]$case.points; text = ($case.text -ne ''); master = $definition; steps = $steps }
	}
	$doc.SaveAs((Join-Path $out 'routable-masters.vsdx')) | Out-Null
	[ordered]@{ version = $app.Version + '.' + $app.Build; cases = $results } | ConvertTo-Json -Depth 12 -Compress | Set-Content -Encoding utf8NoBOM (Join-Path $out 'routable-masters.json')
	"Recorded $($results.Count) cases in $out."
} finally {
	foreach ($d in @($app.Documents)) { $d.Saved = $true }
	$app.Quit()
}
