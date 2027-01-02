param([Parameter(Mandatory = $true)][string]$OutputDirectory)
# Records what native Visio 16 makes of connectors from masters of a drawing's own that are not built like
# the Dynamic connector: routable ones (ObjType 2) that guard a turn, a flip or a pin, and lines that Visio
# does not route (ObjType 0), with constants in their box or path. line-masters-native.vsdx holds each
# connector glued to two rectangles, one page each; line-masters-native.json has its cells after every step.
# Asserted in src/core/visio/edit-stencil-masters.test.ts. COM only: an invisible application of its own.
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $OutputDirectory | Out-Null
$out = (Resolve-Path $OutputDirectory).Path
$file = Join-Path $out 'line-masters-native.vsdx'
if (Test-Path $file) { Remove-Item $file }
$app = New-Object -ComObject Visio.InvisibleApp
$app.AlertResponse = 7
$names = 'PinX', 'PinY', 'Width', 'Height', 'LocPinX', 'LocPinY', 'Angle', 'FlipX', 'FlipY', 'BeginX', 'BeginY', 'EndX', 'EndY', 'TxtPinX', 'TxtPinY'
function Round6($value) { [Math]::Round($value, 6) + 0 }
function Get-State($shape) {
	$cells = [ordered]@{}
	foreach ($name in $names) { $cells[$name] = Round6 $shape.CellsU($name).ResultIU }
	$paths = @()
	for ($path = 0; $path -lt $shape.GeometryCount; $path++) {
		$rows = @()
		for ($row = 1; $row -lt $shape.RowCount(10 + $path); $row++) { $rows += , @((Round6 $shape.CellsSRC(10 + $path, $row, 0).ResultIU), (Round6 $shape.CellsSRC(10 + $path, $row, 1).ResultIU)) }
		$paths += , $rows
	}
	[ordered]@{ cells = $cells; paths = $paths }
}
function Set-Path($shape, [int]$path, $rows) {
	while ($shape.GeometryCount -le $path) { $new = $shape.AddSection(10 + $shape.GeometryCount); [void]$shape.AddRow($new, 0, 137) }
	for ($i = $shape.RowCount(10 + $path) - 1; $i -ge 1; $i--) { $shape.DeleteRow(10 + $path, $i) }
	$index = 1
	foreach ($row in $rows) {
		$tag = if ($row.Count -eq 6) { 143 } elseif ($index -eq 1) { 138 } else { 139 }
		[void]$shape.AddRow(10 + $path, $index, $tag)
		for ($i = 0; $i -lt $row.Count; $i++) { $shape.CellsSRC(10 + $path, $index, $i).FormulaForceU = $row[$i] }
		$index++
	}
	$shape.CellsSRC(10 + $path, 0, 0).FormulaU = 'TRUE'
}
$beside = @(@('0', 'Height*0.5+0.1 in'), @('Width', 'Height*0.5+0.1 in'))
$turn = 'GUARD(ATAN2(EndY-BeginY,EndX-BeginX))'
$box = @{ Width = 'GUARD(ABS(EndX-BeginX))'; Height = 'GUARD(ABS(EndY-BeginY))'; FlipX = 'GUARD(EndX<BeginX)'; FlipY = 'GUARD(EndY<BeginY)'; Angle = 'GUARD(0 deg)' }
$run = @{ Width = 'GUARD(SQRT((EndX-BeginX)^2+(EndY-BeginY)^2))'; Height = 'GUARD(0.25 in)'; Angle = $turn }
$along = @(@('0', 'Height*0.5'), @('Width', 'Height*0.5'))
$fixed = @(@('0 in', '0 in'), @('1 in', '0.3 in'))
$cases = @(
	@{ name = 'routed, turned'; type = 2; cells = @{ Angle = $turn } }
	@{ name = 'routed, pin from the begin'; type = 2; cells = @{ PinX = 'GUARD(BeginX+Width/2)'; PinY = 'GUARD(BeginY+Height/2)' } }
	@{ name = 'routed, flipped'; type = 2; cells = $box }
	@{ name = 'routed, pin in the corner'; type = 2; cells = @{ LocPinX = 'GUARD(0 in)'; LocPinY = 'GUARD(0 in)' } }
	@{ name = 'routed, turned, two paths'; type = 2; cells = $run; more = @(, $beside) }
	@{ name = 'routed, turned, with text'; type = 2; cells = @{ Angle = $turn; TxtPinX = 'Width*0.3'; TxtPinY = 'Height*0.3' }; text = 'ab' }
	@{ name = 'routed, path from the first'; type = 2; more = @(, @(@('Geometry1.X2', 'Geometry1.Y2'), @('Geometry1.X2+Width*0.1', 'Height*0.5'), @('Geometry1.X1+0.2 in', 'Geometry1.Y1'))) }
	@{ name = 'plain line'; type = 0 }
	@{ name = 'plain, path of constants'; type = 0; first = $fixed }
	@{ name = 'plain, second path of constants'; type = 0; cells = $run; first = $along; more = @(, @(@('0.1 in', '0.2 in'), @('0.4 in', '0.3 in'))) }
	@{ name = 'plain, ellipse of constants'; type = 0; cells = $run; first = $along; more = @(, @(, @('0.3 in', '0.125 in', '0.4 in', '0.125 in', '0.3 in', '0.225 in'))) }
	@{ name = 'plain, box with constants'; type = 0; cells = $box; first = $fixed }
	@{ name = 'plain, pinned to the begin'; type = 0; cells = @{ PinX = 'GUARD(BeginX)'; PinY = 'GUARD(BeginY)'; Width = '1 in'; Height = '0.5 in'; LocPinX = '0 in'; LocPinY = '0 in'; Angle = '0 deg' }; first = $fixed }
	@{ name = 'plain, fixed box'; type = 0; cells = @{ PinX = '4 in'; PinY = '4 in'; Width = '1 in'; Height = '0.5 in'; Angle = '0 deg' }; first = $fixed }
	@{ name = 'plain, only turned'; type = 0; cells = @{ Width = '1 in'; Height = '0.5 in'; Angle = $turn }; first = $fixed }
	@{ name = 'plain, half the way'; type = 0; cells = @{ Width = 'GUARD(SQRT((EndX-BeginX)^2+(EndY-BeginY)^2)/2)'; Height = 'GUARD(0.25 in)'; Angle = $turn }; first = $along }
)
try {
	$doc = $app.Documents.Add('')
	$results = @()
	$draft = $doc.Pages.Item(1)
	foreach ($case in $cases) {
		$line = $draft.DrawLine(1, 1, 2, 2)
		$line.CellsU('ObjType').FormulaU = "$($case.type)"
		if ($case.cells) { foreach ($name in $case.cells.Keys) { $line.CellsU($name).FormulaForceU = $case.cells[$name] } }
		if ($case.first) { Set-Path $line 0 $case.first }
		if ($case.more) { for ($i = 0; $i -lt $case.more.Count; $i++) { Set-Path $line ($i + 1) $case.more[$i] } }
		$master = $doc.Masters.Add()
		[void]$master.Drop($line, 0, 0)
		$line.Delete()
		$page = $doc.Pages.Add()
		$page.Name = $case.name
		$page.PageSheet.CellsU('PageWidth').ResultIU = 20
		$page.PageSheet.CellsU('PageHeight').ResultIU = 20
		$a = $page.DrawRectangle(2.5, 4.5, 3.5, 5.5)
		$b = $page.DrawRectangle(8.5, 2.5, 9.5, 3.5)
		$c = $page.Drop($master, 5, 8)
		if ($case.text) { $c.Text = $case.text }
		if ($case.type -eq 2) { $c.CellsU('BeginX').GlueTo($a.CellsU('PinX')); $c.CellsU('EndX').GlueTo($b.CellsU('PinX')) }
		else {
			# Visio glues a line that it does not route to connection points only.
			foreach ($shape in $a, $b) {
				foreach ($point in @('Width', 'Height*0.5'), @('0', 'Height*0.5')) {
					$row = $shape.AddRow(7, -2, 153)
					$shape.CellsSRC(7, $row, 0).FormulaU = $point[0]; $shape.CellsSRC(7, $row, 1).FormulaU = $point[1]
				}
			}
			$c.CellsU('BeginX').GlueTo($a.CellsSRC(7, 0, 0)); $c.CellsU('EndX').GlueTo($b.CellsSRC(7, 1, 0))
		}
		$results += [ordered]@{ name = $case.name; type = $case.type; ids = @($b.ID, $c.ID); steps = @() }
	}
	$draft.Delete(0)
	$doc.SaveAs($file) | Out-Null
	$doc.Close()
	$doc = $app.Documents.OpenEx($file, 2 + 8)
	for ($i = 0; $i -lt $cases.Count; $i++) {
		$page = $doc.Pages.ItemU($cases[$i].name)
		$b = $page.Shapes.ItemFromID($results[$i].ids[0]); $c = $page.Shapes.ItemFromID($results[$i].ids[1])
		$steps = @(@(9, 9), @(9, 5), @(3, 9), @(0.5, 2), @(8, 10))
		if ($cases[$i].type -eq 2) { $steps += 'curved', @(9, 7), @(9, 2), 'straight', @(9, 8) }
		foreach ($step in $steps) {
			if ($step -eq 'curved') { $c.CellsU('ConLineRouteExt').FormulaU = '2' }
			elseif ($step -eq 'straight') { $c.CellsU('ConLineRouteExt').FormulaU = '1'; $c.CellsU('ShapeRouteStyle').FormulaU = '16' }
			else { $b.SetCenter($step[0], $step[1]) }
			$results[$i].steps += [ordered]@{ do = $step; state = Get-State $c }
		}
	}
	[ordered]@{ version = $app.Version + '.' + $app.Build; cases = $results } | ConvertTo-Json -Depth 12 -Compress | Set-Content -Encoding utf8NoBOM (Join-Path $out 'line-masters-native.json')
	"Recorded $($results.Count) cases in $out."
} finally {
	foreach ($d in @($app.Documents)) { $d.Saved = $true }
	$app.Quit()
}
