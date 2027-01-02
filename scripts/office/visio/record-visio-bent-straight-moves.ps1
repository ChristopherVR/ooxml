param(
	[Parameter(Mandatory = $true)][string]$Source,
	[Parameter(Mandatory = $true)][string]$OutputDirectory
)
# Records what native Visio 16 does with the bends of a straight connector when its ends, the shapes it
# is glued to or the connector itself move. -Source is src/core/visio/__fixtures__/bent-straight-native.vsdx,
# whose connectors were bent by hand. bent-straight-moves-native.vsdx holds each case before its steps, one
# page each, and bent-straight-moves-native.json the connector after each step. Asserted in
# src/core/visio/edit-connector-bend.test.ts. COM only: an invisible application of its own.
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $OutputDirectory | Out-Null
$out = (Resolve-Path $OutputDirectory).Path
$file = Join-Path $out 'bent-straight-moves-native.vsdx'
Copy-Item (Resolve-Path $Source).Path $file -Force
$app = New-Object -ComObject Visio.InvisibleApp
$app.AlertResponse = 7
function Round6($value) { [Math]::Round($value, 6) + 0 }
function Get-State($shape) {
	$path = @()
	$x = $shape.CellsU('PinX').ResultIU - $shape.CellsU('LocPinX').ResultIU
	$y = $shape.CellsU('PinY').ResultIU - $shape.CellsU('LocPinY').ResultIU
	for ($row = 1; $row -lt $shape.RowCount(10); $row++) {
		$path += , @((Round6 ($x + $shape.CellsSRC(10, $row, 0).ResultIU)), (Round6 ($y + $shape.CellsSRC(10, $row, 1).ResultIU)))
	}
	[ordered]@{ path = $path; code = $shape.CellsU('ConFixedCode').ResultIU; label = @((Round6 ($x + $shape.CellsU('TxtPinX').ResultIU)), (Round6 ($y + $shape.CellsU('TxtPinY').ResultIU))) }
}
# Every page: box 'a' on the left of the connector, 'z' on its right and 't' apart. The connector with one
# bend runs (3, 6.5), (4.4, 6.5), (5, 5.5); the one with two (5.5, 6.5), (5.9, 5.5), (7.5, 6.6), (7.5, 5.5).
$round = @(@('move', 'z', 6.5, 5.5), @('move', 'z', 6.5, 7.5), @('move', 'a', 2, 6.5), @('move', 'a', 2, 6.8))
$cases = @(
	@{ name = 'whole shapes'; steps = $round }
	@{ name = 'connection points'; glue = 'points'; steps = $round }
	@{ name = 'ovals'; kind = 'oval'; steps = $round }
	@{ name = 'a line with two bends'; line = 'Two bends'; steps = @(@('move', 'z', 9, 5.5), @('move', 'z', 9, 7.5), @('move', 'a', 4.5, 6.5), @('move', 'a', 4.5, 6.8)) }
	@{ name = 'sizes'; steps = @(@('size', 'z', 0.6, 1), @('size', 'z', 0.6, 2), @('size', 'a', 1.4, 0.8)) }
	@{ name = 'free ends'; glue = 'none'; steps = @(@('end', 'end', 6, 5.5), @('end', 'end', 6, 7.5), @('end', 'begin', 2.5, 6.8), @('line', 'c', 6, 3)) }
	@{ name = 'one end of two glued'; steps = @(@('end', 'end', 7, 4), @('move', 'a', 2.5, 7)) }
	@{ name = 'moved as a whole'; steps = @(, @('line', 'c', 7, 2)) }
	@{ name = 'moved as a whole, points'; glue = 'points'; steps = @(, @('line', 'c', 7, 2)) }
	@{ name = 'glued to a box'; steps = @(@('glue', 't', 7.5, 8), @('move', 't', 8, 8)) }
	@{ name = 'glued to an oval'; kind = 'oval'; steps = @(@('glue', 't', 7.5, 8), @('move', 't', 8, 8)) }
	@{ name = 'never again'; code = 2; steps = @(@('move', 'z', 3.5, 5.5), @('move', 'z', 4.7, 6)) }
	@{ name = 'freely'; code = 0; steps = @(, @('move', 'z', 6.5, 5.5)) }
	@{ name = 'freely, points'; code = 0; glue = 'points'; steps = @(, @('move', 'z', 6.5, 5.5)) }
	@{ name = 'code 4'; code = 4; steps = @(, @('move', 'z', 6.5, 5.5)) }
	@{ name = 'code 5'; code = 5; steps = @(, @('move', 'z', 6.5, 5.5)) }
	@{ name = 'code 6'; code = 6; steps = @(, @('move', 'z', 6.5, 5.5)) }
	@{ name = 'through the end shape'; steps = @(, @('move', 'z', 4, 5.2)) }
	@{ name = 'through the begin shape'; steps = @(, @('move', 'a', 5.2, 6.2)) }
	@{ name = 'through an oval'; kind = 'oval'; steps = @(, @('move', 'a', 5.6, 6.5)) }
	@{ name = 'through the end shape, points'; glue = 'points'; steps = @(, @('move', 'z', 4, 5.2)) }
	@{ name = 'through the end shape, end glued only'; glue = 'end'; steps = @(, @('move', 'z', 4, 5.2)) }
	@{ name = 'through the begin shape, begin glued only'; glue = 'begin'; steps = @(, @('move', 'a', 5.2, 6.2)) }
	# The line leaves through the next side of the box: closer to the end than twice LineToLine (2.5 mm here) or not.
	@{ name = 'off a near corner'; height = 0.3; steps = @(, @('move', 'a', 4.2, 6.8)) }
	@{ name = 'off a far corner'; height = 0.4; steps = @(, @('move', 'a', 4.2, 6.85)) }
	@{ name = 'off a far corner, lines apart sideways'; height = 0.4; page = @{ LineToLineX = '0.25 in' }; steps = @(, @('move', 'a', 4.2, 6.85)) }
	@{ name = 'off a far corner, lines apart upwards'; height = 0.4; page = @{ LineToLineY = '0.25 in' }; steps = @(, @('move', 'a', 4.2, 6.85)) }
	@{ name = 'off a near side'; line = 'Two bends'; glue = 'begin'; over = 0.36; steps = @(, @('move', 'a', 5.57, 5.6)) }
	@{ name = 'off a far side'; line = 'Two bends'; glue = 'begin'; over = 0.8; steps = @(, @('move', 'a', 5.35, 5.6)) }
	@{ name = 'off a far side, lines apart sideways'; line = 'Two bends'; glue = 'begin'; over = 0.8; page = @{ LineToLineX = '0.25 in' }; steps = @(, @('move', 'a', 5.35, 5.6)) }
	@{ name = 'off a far side, lines apart upwards'; line = 'Two bends'; glue = 'begin'; over = 0.8; page = @{ LineToLineY = '0.25 in' }; steps = @(, @('move', 'a', 5.35, 5.6)) }
	# Both its shapes move by the same way: as one selection, in a group, one of them in a group, or by a formula.
	@{ name = 'one selection'; steps = @(, @('together', 'a z', 0.5, 1.5)) }
	@{ name = 'one selection, points'; glue = 'points'; steps = @(, @('together', 'a z', 0.5, 1.5)) }
	@{ name = 'one group'; steps = @(@('group', 'a z', 0.5, 1), @('group', 'a z', -1, 0.3)) }
	@{ name = 'one group, points'; glue = 'points'; steps = @(, @('group', 'a z', 0.5, 1)) }
	@{ name = 'one group, never again'; code = 2; steps = @(, @('group', 'a z', 0.5, 1)) }
	@{ name = 'a group and the other shape'; steps = @(@('with z', 'a t', 0.5, 1), @('with z', 'a t', 2.2, -0.3)) }
	@{ name = 'a group and the other shape, never again'; code = 2; steps = @(@('with z', 'a t', 0.5, 1), @('with z', 'a t', 2.2, -0.3)) }
	@{ name = 'one shape follows the other'; follows = $true; steps = @(, @('move', 'a', 3, 7.5)) }
	@{ name = 'one shape follows the other, never again'; code = 2; follows = $true; steps = @(, @('move', 'a', 3, 7.5)) }
	# The last bend comes to lie in the oval, or beside it in its box.
	@{ name = 'an oval over a bend'; line = 'Two bends'; kind = 'oval'; steps = @(, @('move', 'z', 7.42, 6.55)) }
	@{ name = 'an oval beside a bend'; line = 'Two bends'; kind = 'oval'; steps = @(, @('move', 'z', 7.93, 6.17)) }
)
try {
	$doc = $app.Documents.OpenEx($file, 8)
	$first = $doc.Pages.Item(1)
	$results = @()
	foreach ($case in $cases) {
		$page = $first.Duplicate()
		$page.Name = $case.name
		$wanted = if ($case.line) { $case.line } else { 'One bend' }
		for ($i = $page.Shapes.Count; $i -ge 1; $i--) { if ($page.Shapes.Item($i).NameU -notlike "$wanted*") { $page.Shapes.Item($i).Delete() } }
		$c = $page.Shapes.Item(1)
		if ($case.page) { foreach ($name in $case.page.Keys) { $page.PageSheet.CellsU($name).FormulaU = $case.page[$name] } }
		$half = if ($case.height) { $case.height / 2 } else { 0.5 }
		$bx = $c.CellsU('BeginX').ResultIU; $by = $c.CellsU('BeginY').ResultIU; $ex = $c.CellsU('EndX').ResultIU; $ey = $c.CellsU('EndY').ResultIU
		$shapes = @{}
		$left = if ($case.over) { @('a', ($bx - $case.over / 2), $by, ($bx + $case.over / 2), ($by + 1)) } else { @('a', ($bx - 1), ($by - $half), $bx, ($by + $half)) }
		foreach ($box in $left, @('z', $ex, ($ey - 0.5), ($ex + 1), ($ey + 0.5)), @('t', 10.0, 1.0, 11.0, 2.0)) {
			$shape = if ($case.kind -eq 'oval') { $page.DrawOval($box[1], $box[2], $box[3], $box[4]) } else { $page.DrawRectangle($box[1], $box[2], $box[3], $box[4]) }
			$shape.Name = $box[0]; $shapes[$box[0]] = $shape
			if ($case.glue -eq 'points') {
				foreach ($point in @('Width', 'Height*0.5'), @('0', 'Height*0.5')) {
					$row = $shape.AddRow(7, -2, 153)
					$shape.CellsSRC(7, $row, 0).FormulaU = $point[0]; $shape.CellsSRC(7, $row, 1).FormulaU = $point[1]
				}
			}
		}
		if ($case.glue -eq 'points') { $c.CellsU('BeginX').GlueTo($shapes.a.CellsSRC(7, 0, 0)); $c.CellsU('EndX').GlueTo($shapes.z.CellsSRC(7, 1, 0)) }
		else {
			if ($case.glue -notin 'none', 'end') { $c.CellsU('BeginX').GlueTo($shapes.a.CellsU('PinX')) }
			if ($case.glue -notin 'none', 'begin') { $c.CellsU('EndX').GlueTo($shapes.z.CellsU('PinX')) }
		}
		if ($case.follows) {
			$shapes.z.CellsU('PinX').FormulaU = "Sheet.$($shapes.a.ID)!PinX+3 in"
			$shapes.z.CellsU('PinY').FormulaU = "Sheet.$($shapes.a.ID)!PinY-1 in"
		}
		if ($null -ne $case.code) { $c.CellsU('ConFixedCode').FormulaForceU = "$($case.code)" }
		$results += [ordered]@{ name = $case.name; ids = [ordered]@{ a = $shapes.a.ID; z = $shapes.z.ID; t = $shapes.t.ID; c = $c.ID }; start = Get-State $c; steps = @() }
	}
	$first.Delete(0)
	$doc.Save() | Out-Null
	$doc.Close()
	# The steps start from the file, as they do here.
	$doc = $app.Documents.OpenEx($file, 2 + 8)
	for ($i = 0; $i -lt $cases.Count; $i++) {
		$case = $cases[$i]; $ids = $results[$i].ids
		$page = $doc.Pages.ItemU($case.name)
		$c = $page.Shapes.ItemFromID($ids.c)
		$shapes = @{}; foreach ($name in 'a', 'z', 't') { $shapes[$name] = $page.Shapes.ItemFromID($ids[$name]) }
		$group = $null
		foreach ($step in $case.steps) {
			$what, $which, [double]$x, [double]$y = $step
			if ($what -in 'together', 'group', 'with z') {
				$selection = $page.CreateSelection(0)
				foreach ($name in $which.Split(' ')) { if (-not $group) { $selection.Select($shapes[$name], 2) } }
				if ($what -ne 'together' -and -not $group) { $group = $selection.Group(); $selection = $page.CreateSelection(0) }
				if ($group) { $selection.Select($group, 2) }
				if ($what -eq 'with z') { $selection.Select($shapes.z, 2) }
				$selection.Move($x, $y)
			}
			switch ($what) {
				'move' { $shapes[$which].SetCenter($x, $y) }
				'size' { $shapes[$which].CellsU('Width').ResultIU = $x; $shapes[$which].CellsU('Height').ResultIU = $y }
				'end' { if ($which -eq 'end') { $c.SetEnd($x, $y) } else { $c.SetBegin($x, $y) } }
				'line' { $c.SetCenter($x, $y) }
				'glue' { $shapes[$which].SetCenter($x, $y); $c.CellsU('EndX').GlueTo($shapes[$which].CellsU('PinX')) }
			}
			$results[$i].steps += [ordered]@{ do = $step; state = Get-State $c }
		}
	}
	[ordered]@{ version = $app.Version + '.' + $app.Build; cases = $results } | ConvertTo-Json -Depth 8 -Compress | Set-Content -Encoding utf8NoBOM (Join-Path $out 'bent-straight-moves-native.json')
	"Recorded $($results.Count) cases in $out."
} finally {
	foreach ($d in @($app.Documents)) { $d.Saved = $true }
	$app.Quit()
}
