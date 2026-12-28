param([Parameter(Mandatory = $true)][string]$OutputDirectory)
# Records where native Visio puts Dynamic connectors that would lie on each other, on another line or
# on a shape: the places along a side without connection points, the other sides a pair of shapes with
# points takes, the lanes between two shapes for each LineAdjustFrom, LineAdjustTo and RouteStyle, and
# the way an unglued connector takes around several shapes. Writes connector-lanes.json: for each case
# its page cells, shapes (as below), connectors (begin and end) and the page points of every connector once all are drawn.
# COM only: an invisible application, no keystrokes and no screen capture. No drawing is saved.
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $OutputDirectory | Out-Null
$out = (Resolve-Path $OutputDirectory).Path
$app = New-Object -ComObject Visio.InvisibleApp
$app.AlertResponse = 7
$app.UndoEnabled = $false
$defaults = [ordered]@{
	LineAdjustFrom = 0; LineAdjustTo = 0; RouteStyle = 0; LineToLineX = 0.125; LineToLineY = 0.125
	LineToNodeX = 0.125; LineToNodeY = 0.125; AvenueSizeX = 0.375; AvenueSizeY = 0.375
	BlockSizeX = 0.25; BlockSizeY = 0.25; LineRouteExt = 0; LineJumpCode = 0; PageWidth = 40; PageHeight = 40
}
$cases = [System.Collections.Generic.List[object]]::new()
# A shape is x, y, width, height and then any of: a number (its angle in radians), 'points' (four
# connection points in the middle of its sides: bottom, right, top, left) and 'block' (ObjType 1).
# A connector is two ends: a shape number from 1, 'shape.point' from 1, or a point as x,y.
function Add-Case([string]$name, [object[]]$shapes, [object[]]$connectors, [hashtable]$page = @{}) {
	$cases.Add(@{ name = $name; shapes = $shapes; connectors = $connectors; page = $page })
}
function Repeat([string]$from, [string]$to, [int]$count) { , @(1..$count | ForEach-Object { , @($from, $to) }) }
$row = { param([int]$count, [double]$rise) 1..$count | ForEach-Object { , @(3, ($_ * 1.1), 1, 1, 'points'); , @(9, ($_ * 1.1 + $rise), 1, 1, 'points') } }
$rows = { param([int]$count) 1..$count | ForEach-Object { , @("$(2 * $_ - 1).2", "$(2 * $_).4") } }

foreach ($q in @(@(1, 0.125), @(2, 0.125), @(4, 0.125), @(1, 0.25), @(2, 0.25), @(1, 0.5), @(2, 0.5), @(1, 0.0625))) {
	Add-Case "side of $($q[0]) in, lines $($q[1]) in apart" @(@(3, 5, 2, $q[0]), @(9, 5, 2, $q[0])) (Repeat 1 2 ([math]::Min(15, $(if ($q[1] -eq 0.5 -and $q[0] -eq 1) { 3 } elseif ($q[1] -ge 0.25 * $q[0]) { 7 } else { 15 })))) @{ LineToLineX = $q[1]; LineToLineY = $q[1] }
}
Add-Case 'sides that share a part' @(@(3, 5, 2, 2), @(9, 5.5, 2, 2)) (Repeat 1 2 7)
Add-Case 'sides of two sizes' @(@(3, 5, 2, 1), @(9, 5, 2, 2)) (Repeat 1 2 7)
Add-Case 'one above the other' @(@(5, 9, 2, 2), @(5, 3, 2, 2)) (Repeat 1 2 7)
Add-Case 'right to left' @(@(9, 5, 2, 2), @(3, 5, 2, 2)) (Repeat 1 2 7)
Add-Case 'spacing across only' @(@(3, 5, 2, 2), @(9, 5, 2, 2)) (Repeat 1 2 5) @{ LineToLineX = 0.5 }
Add-Case 'both directions' @(@(3, 5, 2, 2), @(9, 5, 2, 2)) @(@(1, 2), @(2, 1), @(1, 2), @(2, 1), @(1, 2))
Add-Case 'no line separated' @(@(3, 5, 2, 2), @(9, 5, 2, 2)) (Repeat 1 2 5) @{ LineAdjustFrom = 2 }
foreach ($t in 0.2, -0.4, 1.2) { Add-Case "first shape turned $t" @(@(3, 5, 2, 1.5, $t), @(9, 5, 2, 2)) (Repeat 1 2 3) }
Add-Case 'both turned' @(@(3, 5, 2, 1.5, 0.3), @(9, 5.6, 2, 1, 0.7)) (Repeat 1 2 3)
Add-Case 'shape between' @(@(3, 5, 2, 6), @(9, 5, 2, 1, 'block'), @(13, 4.6, 2, 3)) (Repeat 1 3 3)
Add-Case 'shape between, two ways past' @(@(3, 5, 2, 6), @(9, 4.6, 2, 1, 'block'), @(13, 5, 2, 6)) (Repeat 1 3 5)
Add-Case 'two shapes between' @(@(3, 5, 2, 6), @(9, 6, 2, 1, 'block'), @(7, 3.4, 1, 1, 'block'), @(13, 5, 2, 6)) (Repeat 1 4 4)
Add-Case 'elbows' @(@(3, 5, 2, 2), @(9, 9, 2, 2)) (Repeat 1 2 15)
Add-Case 'elbows of turned shapes' @(@(3, 5, 2, 2, 0.3), @(9, 9, 2, 2, 0.3)) (Repeat 1 2 5)
Add-Case 'elbow of one turned shape' @(@(3, 5, 2, 1, 0.5), @(9, 9, 2, 1)) (Repeat 1 2 5)
Add-Case 'elbows with points at the begin' @(@(3, 5, 2, 2, 'points'), @(9, 9, 2, 2)) (Repeat 1 2 4)
Add-Case 'elbows with points at the end' @(@(3, 5, 2, 2), @(9, 9, 2, 2, 'points')) (Repeat 1 2 4)
Add-Case 'elbows with points' @(@(3, 5, 2, 2, 'points'), @(9, 9, 2, 2, 'points')) (Repeat 1 2 3)
Add-Case 'elbows to several shapes' @(@(3, 5, 2, 2), @(9, 9, 2, 2), @(9, 12, 2, 2), @(9, 15, 2, 2), @(-3, 12, 2, 2)) @(@(1, 2), @(1, 3), @(1, 4), @(1, 5))
Add-Case 'elbows from several shapes' @(@(12, 3, 2, 2), @(3, 5, 1, 1), @(3, 7, 1, 1), @(3, 9, 1, 1), @(3, 11, 1, 1)) @(@(2, 1), @(3, 1), @(4, 1), @(5, 1))
Add-Case 'sides, every line together' @(@(3, 5, 2, 2), @(9, 5, 2, 2)) (Repeat 1 2 3) @{ LineAdjustTo = 1 }
foreach ($style in 1..22) {
	Add-Case "sides, style $style" @(@(3, 5, 2, 2), @(9, 5, 2, 2)) (Repeat 1 2 2) @{ RouteStyle = $style }
	Add-Case "sides above each other, style $style" @(@(5, 9, 2, 2), @(5, 3, 2, 2)) (Repeat 1 2 2) @{ RouteStyle = $style }
}
foreach ($style in 2, 7, 8, 14, 15, 16) {
	Add-Case "straight style $style" @(@(3, 5, 2, 2), @(9, 9, 3, 1), @(9, 2, 2, 2), @(6, 7, 1, 1, 'block')) @(@(1, 2), @(1, 3), @(3, 2)) @{ RouteStyle = $style }
	Add-Case "straight style $style, points" @(@(3, 5, 2, 2, 'points'), @(9, 9, 3, 1, 'points')) (Repeat 1 2 2) @{ RouteStyle = $style }
}
Add-Case 'sides above each other, shifted' @(@(5, 9, 2, 2), @(5.6, 3, 2, 2)) (Repeat 1 2 4)
Add-Case 'sides that are full' @(@(3, 5, 2, 1), @(9, 5, 2, 1)) (Repeat 1 2 5) @{ LineToLineX = 0.5; LineToLineY = 0.5 }
Add-Case 'elbows, no line separated' @(@(3, 5, 2, 2), @(9, 9, 2, 2)) (Repeat 1 2 3) @{ LineAdjustFrom = 2 }
Add-Case 'elbows on one level' @(@(3, 5, 2, 2), @(12, 12, 2, 2), @(-9, 12, 2, 2)) @(@(1, 2), @(1, 3))
Add-Case 'unrelated elbows on one level' @(@(3, 5, 2, 2), @(9, 12, 2, 2), @(-9, 12, 2, 2), @(-3, 5, 2, 2)) @(@(1, 2), @(4, 3))
Add-Case 'points, level' @(@(3, 5, 2, 2, 'points'), @(9, 5, 2, 2, 'points')) (Repeat 1 2 6)
Add-Case 'points, level to the left' @(@(9, 5, 2, 2, 'points'), @(3, 5, 2, 2, 'points')) (Repeat 1 2 4)
Add-Case 'points, upwards' @(@(3, 5, 2, 2, 'points'), @(3, 10, 2, 2, 'points')) (Repeat 1 2 4)
Add-Case 'points, downwards' @(@(3, 10, 2, 2, 'points'), @(3, 5, 2, 2, 'points')) (Repeat 1 2 4)
Add-Case 'points, half an inch up' @(@(3, 5, 2, 2, 'points'), @(9, 5.5, 2, 2, 'points')) (Repeat 1 2 4)
Add-Case 'points, half an inch down' @(@(3, 5, 2, 2, 'points'), @(9, 4.5, 2, 2, 'points')) (Repeat 1 2 4)
Add-Case 'points, 0.05 in up' @(@(3, 5, 2, 2, 'points'), @(9, 5.05, 2, 2, 'points')) (Repeat 1 2 3)
Add-Case 'points, tall end' @(@(3, 5, 2, 2, 'points'), @(9, 5, 2, 4, 'points')) (Repeat 1 2 3)
Add-Case 'points at the begin' @(@(3, 5, 2, 2, 'points'), @(9, 5, 2, 2)) (Repeat 1 2 3)
Add-Case 'points at the end' @(@(3, 5, 2, 2), @(9, 5, 2, 2, 'points')) (Repeat 1 2 3)
Add-Case 'points, a line already there' @(@(3, 5, 2, 2, 'points'), @(9, 5, 2, 2, 'points'), @(6, 9, 1, 1, 'points')) @(@(3, 1), @(1, 2), @(1, 2))
Add-Case 'points, a shape above' @(@(3, 5, 2, 2, 'points'), @(9, 5, 2, 2, 'points'), @(6, 6.5, 1, 1, 'block')) (Repeat 1 2 3)

# Lanes: each line runs from a right point to a left point, so their upright runs share one gap.
$pair = @(@(3, 3, 1, 1, 'points'), @(9, 6, 1, 1, 'points'), @(3, 5, 1, 1, 'points'), @(9, 8, 1, 1, 'points'))
$lines = @(@('1.2', '2.4'), @('3.2', '4.4'), @('1.2', '4.4'))
foreach ($from in 0..3) { foreach ($to in 0..3) { Add-Case "separate $from, overlap $to" $pair $lines @{ LineAdjustFrom = $from; LineAdjustTo = $to } } }
# Two unrelated lines and one that shares a shape with the first, for every style and direction.
$ways = [ordered]@{
	right = @(3, 3, 9, 6, 0, 2, '2', '4'); left = @(9, 3, 3, 6, 0, 2, '4', '2')
	up = @(3, 3, 6, 9, 2, 0, '3', '1'); down = @(3, 9, 6, 3, 2, 0, '1', '3')
}
foreach ($style in 1..22) {
	foreach ($way in $ways.Keys) {
		$w = $ways[$way]
		$four = @(@($w[0], $w[1], 1, 1, 'points'), @($w[2], $w[3], 1, 1, 'points'), @(($w[0] + $w[4]), ($w[1] + $w[5]), 1, 1, 'points'), @(($w[2] + $w[4]), ($w[3] + $w[5]), 1, 1, 'points'))
		Add-Case "style $style $way" $four @(@("1.$($w[6])", "2.$($w[7])"), @("3.$($w[6])", "4.$($w[7])"), @("1.$($w[6])", "4.$($w[7])")) @{ RouteStyle = $style; LineAdjustFrom = 3 }
	}
}
Add-Case 'lanes' (& $row 9 11) (& $rows 9)
foreach ($q in @(@(0.375, 0.25, 0.125), @(0.375, 0.25, 0.0625), @(0.375, 1, 0.125))) {
	Add-Case "flowchart lanes, avenue $($q[0]), block $($q[1]), lines $($q[2])" (& $row 9 11) (& $rows 9) @{ RouteStyle = 5; AvenueSizeX = $q[0]; AvenueSizeY = $q[0]; BlockSizeX = $q[1]; BlockSizeY = $q[1]; LineToLineX = $q[2]; LineToLineY = $q[2] }
}
Add-Case 'lanes downwards' (& $row 9 -11) (& $rows 9)
$back = { param([int]$count, [double]$rise) 1..$count | ForEach-Object { , @(9, ($_ * 1.1), 1, 1, 'points'); , @(3, ($_ * 1.1 + $rise), 1, 1, 'points') } }
$backs = { param([int]$count) 1..$count | ForEach-Object { , @("$(2 * $_ - 1).4", "$(2 * $_).2") } }
Add-Case 'lanes to the left' (& $back 9 11) (& $backs 9)
Add-Case 'lanes to the left, downwards' (& $back 9 -11) (& $backs 9)
Add-Case 'flowchart lanes to the left' (& $back 9 11) (& $backs 9) @{ RouteStyle = 5 }
Add-Case 'flowchart lanes to the left, lines 0.0625' (& $back 9 11) (& $backs 9) @{ RouteStyle = 5; LineToLineX = 0.0625; LineToLineY = 0.0625 }
foreach ($q in @(@(0.75, 0.25, 0.125), @(0.75, 0.5, 0.125), @(0.375, 0.25, 0.25), @(0.375, 0.25, 0.05))) {
	Add-Case "lanes, avenue $($q[0]), block $($q[1]), lines $($q[2])" (& $row 5 11) (& $rows 5) @{ AvenueSizeX = $q[0]; AvenueSizeY = $q[0]; BlockSizeX = $q[1]; BlockSizeY = $q[1]; LineToLineX = $q[2]; LineToLineY = $q[2] }
	Add-Case "lanes downwards, avenue $($q[0]), block $($q[1]), lines $($q[2])" (& $row 5 -11) (& $rows 5) @{ AvenueSizeX = $q[0]; AvenueSizeY = $q[0]; BlockSizeX = $q[1]; BlockSizeY = $q[1]; LineToLineX = $q[2]; LineToLineY = $q[2] }
}
foreach ($q in @(@(0.75, 0.5, 0.25), @(0.75, 0.25, 0.25), @(1.5, 0.5, 0.25), @(1.5, 0.5, 0.5), @(0.375, 0.1, 0.125))) {
	Add-Case "flowchart lanes, avenue $($q[0]), block $($q[1]), lines $($q[2])" (& $row 9 11) (& $rows 9) @{ RouteStyle = 5; AvenueSizeX = $q[0]; AvenueSizeY = $q[0]; BlockSizeX = $q[1]; BlockSizeY = $q[1]; LineToLineX = $q[2]; LineToLineY = $q[2] }
}
foreach ($rise in 1.2, 1.4, 1.5, 1.7) { Add-Case "lanes that share $([math]::Round($rise - 1.1, 1))" (& $row 3 $rise) (& $rows 3) }
foreach ($gap in 0.3, 0.45, 0.5, 0.6, 0.75, 1, 1.5) {
	Add-Case "lanes in a gap of $gap" @(@(3, 5, 1, 1, 'points'), @((4 + $gap), 6.2, 1, 1, 'points'), @(3, 6.1, 1, 1, 'points'), @((4 + $gap), 7.4, 1, 1, 'points')) @(@('1.2', '2.4'), @('3.2', '4.4'))
}

# Around shapes. Every blocker is placeable; the lines are drawn after them.
$free = @{
	'level' = @(2, 5, 12, 5), @(, @(7, 5, 2, 2)); 'level, box above' = @(2, 5, 12, 5), @(, @(7, 5.3, 2, 2)); 'level to the left' = @(12, 5, 2, 5), @(, @(7, 4.7, 2, 2))
	'level, two boxes' = @(2, 5, 14, 5), @(@(6, 5, 2, 2), @(10, 5, 2, 2)); 'level, two boxes on either side' = @(2, 5, 14, 5), @(@(6, 5.3, 2, 2), @(10, 4.7, 2, 2))
	'level, three boxes' = @(2, 5, 20, 5), @(@(6, 5.3, 2, 2), @(10, 4.7, 2, 2), @(14, 5.3, 2, 2)); 'level, taller second box' = @(2, 5, 14, 5), @(@(6, 5.3, 2, 2), @(10, 5, 2, 3))
	'level, second box on the same side' = @(2, 5, 14, 5), @(@(6, 5.3, 2, 2), @(10, 5.2, 2, 2.4)); 'level, second box unevenly' = @(2, 5, 14, 5), @(@(6, 5.3, 2, 2), @(10, 4.6, 2, 2))
	'level, tie and a taller box' = @(2, 5, 14, 5), @(@(6, 5, 2, 2), @(10, 5.5, 2, 3)); 'level, tie and a higher box' = @(2, 5, 14, 5), @(@(6, 5, 2, 2), @(10, 5.4, 2, 2))
	'level, tie and a box on the way back' = @(2, 5, 14, 5), @(@(6, 5, 2, 2), @(10, 6.2, 2, 1)); 'level, taller box on the same side' = @(2, 5, 14, 5), @(@(6, 5.3, 2, 2), @(10, 5.6, 2, 4))
	'upwards' = @(5, 2, 5, 12), @(, @(5, 7, 2, 2)); 'upwards, two boxes on either side' = @(5, 2, 5, 14), @(@(5.3, 6, 2, 2), @(4.7, 10, 2, 2)); 'downwards' = @(5, 12, 5, 2), @(, @(5.2, 7, 2, 2))
	'corner' = @(2, 2, 12, 9), @(, @(7, 5.5, 1, 1)); 'corner, first leg' = @(2, 2, 12, 9), @(, @(2, 6, 2, 2)); 'corner, second leg' = @(2, 2, 12, 9), @(, @(7, 9, 2, 2))
	'corner, first leg of both' = @(2, 2, 12, 9), @(@(2, 6, 2, 2), @(7, 2, 2, 2)); 'corner, upright legs of both' = @(2, 2, 12, 9), @(@(2, 6, 2, 2), @(12, 6, 2, 2)); 'corner, near side' = @(2, 2, 12, 9), @(@(1.6, 6, 2, 2), @(7, 2, 2, 2))
	'corner, far side' = @(2, 2, 12, 9), @(@(2.4, 6, 2, 2), @(7, 2, 2, 2)); 'corner, level legs of both' = @(2, 2, 12, 9), @(@(7, 9, 2, 2), @(7, 2, 2, 2)); 'corner, level legs unevenly' = @(2, 2, 12, 9), @(@(7, 9, 2, 2), @(7, 1.6, 2, 2))
	'corner, second leg of both' = @(2, 2, 12, 9), @(@(7, 9, 2, 2), @(12, 6, 2, 2)); 'corner, both corners' = @(2, 2, 12, 9), @(@(2, 9, 2, 2), @(12, 2, 2, 2)); 'corner, down' = @(2, 9, 12, 2), @(@(2, 6, 2, 2), @(7, 9, 2, 2)); 'corner, down to the left' = @(12, 9, 2, 2), @(@(12, 6, 2, 2), @(7, 9, 2, 2))
}
foreach ($name in $free.Keys | Sort-Object) {
	$ends = $free[$name][0]
	$boxes = @($free[$name][1] | ForEach-Object { , @($_ + 'block') })
	Add-Case "free: $name" $boxes @(, @("$($ends[0]),$($ends[1])", "$($ends[2]),$($ends[3])"))
}
foreach ($kind in '', 'points') {
	$end = if ($kind) { @(2, 2, $kind) } else { @(2, 2) }
	$tag = if ($kind) { 'glued to points' } else { 'glued' }
	Add-Case "${tag}: level" @((@(3, 5) + $end), (@(12, 5) + $end), @(7, 5, 2, 2, 'block')) (Repeat 1 2 1)
	Add-Case "${tag}: level to the left" @((@(3, 5) + $end), (@(-6, 5) + $end), @(-2, 5, 2, 2, 'block')) (Repeat 1 2 1)
	Add-Case "${tag}: level, tall box" @((@(3, 5) + $end), (@(12, 5) + $end), @(7, 5, 2, 4, 'block')) (Repeat 1 2 1)
	Add-Case "${tag}: level, tall box above" @((@(3, 5) + $end), (@(12, 5) + $end), @(7, 5.5, 2, 4, 'block')) (Repeat 1 2 1)
	Add-Case "${tag}: upwards" @((@(3, 5) + $end), (@(3, 14) + $end), @(3, 9, 2, 2, 'block')) (Repeat 1 2 1)
	Add-Case "${tag}: corner, first leg" @((@(3, 5) + $end), (@(12, 12) + $end), @(3, 9, 2, 2, 'block')) (Repeat 1 2 1)
	Add-Case "${tag}: corner, second leg" @((@(3, 5) + $end), (@(12, 12) + $end), @(7, 12, 2, 2, 'block')) (Repeat 1 2 1)
	Add-Case "${tag}: corner, upright legs of both" @((@(3, 5) + $end), (@(12, 12) + $end), @(3, 9, 2, 2, 'block'), @(12, 8, 2, 2, 'block')) (Repeat 1 2 1)
	Add-Case "${tag}: corner, level legs of both" @((@(3, 5) + $end), (@(12, 12) + $end), @(7, 12, 2, 2, 'block'), @(7, 5, 2, 2, 'block')) (Repeat 1 2 1)
	Add-Case "${tag} at the begin: level" @((@(3, 5) + $end), @(7, 5, 2, 2, 'block')) @(, @('1', '12,5'))
	Add-Case "${tag} at the begin: corner, first leg" @((@(3, 5) + $end), @(3, 8, 2, 1, 'block')) @(, @('1', '12,9'))
	Add-Case "${tag} at the begin: corner, level legs of both" @((@(3, 5) + $end), @(7, 9, 2, 2, 'block'), @(7, 5, 2, 2, 'block')) @(, @('1', '12,9'))
	Add-Case "${tag} at the begin: corner, upright legs of both" @((@(3, 5) + $end), @(3, 8, 2, 1, 'block'), @(12, 7, 2, 1, 'block')) @(, @('1', '12,9'))
	Add-Case "${tag} at the end: level" @((@(3, 5) + $end), @(7, 5, 2, 2, 'block')) @(, @('12,5', '1'))
	Add-Case "${tag} at the end: corner, level legs of both" @((@(3, 5) + $end), @(7, 9, 2, 2, 'block'), @(7, 5, 2, 2, 'block')) @(, @('12,9', '1'))
}

# Shapes that are shifted a little, for every style: beside each other and above each other.
$beside = { param([double]$shift, [double]$size, [object[]]$one, [object[]]$other) @((@(10, 10, $size, $size) + $one), (@(16, (10 + $shift), $size, $size) + $other)) }
$above = { param([double]$shift, [double]$size, [object[]]$one, [object[]]$other) @((@(10, 10, $size, $size) + $one), (@((10 + $shift), 16, $size, $size) + $other)) }
foreach ($style in 0..22) {
	Add-Case "shifted, style $style" (& $beside 0.2 1.2 @() @()) (Repeat 1 2 1) @{ RouteStyle = $style }
	Add-Case "shifted above, style $style" (& $above 0.2 1.2 @() @()) (Repeat 1 2 1) @{ RouteStyle = $style }
	Add-Case "shifted, points, style $style" (& $beside 0.2 1.2 @('points') @('points')) (Repeat 1 2 1) @{ RouteStyle = $style }
	Add-Case "shifted above, points, style $style" (& $above 0.2 1.2 @('points') @('points')) (Repeat 1 2 1) @{ RouteStyle = $style }
	Add-Case "far shifted, style $style" (& $beside 3 1.2 @() @()) (Repeat 1 2 1) @{ RouteStyle = $style }
	Add-Case "far shifted above, style $style" (& $above -3 1.2 @('points') @('points')) (Repeat 1 2 1) @{ RouteStyle = $style }
}
# Where the turn changes from the begin to the end of the line, from point to point.
foreach ($style in 4, 6, 9, 11, 13) {
	foreach ($shift in 0.79, 0.81) {
		Add-Case "turn, style $style, shifted $shift" (& $above $shift 1 @('points') @('points')) @(, @('1.3', '2.1')) @{ RouteStyle = $style }
		Add-Case "turn down, style $style, shifted $shift" @(@(10, 16, 1, 1, 'points'), @((10 - $shift), 10, 1, 1, 'points')) @(, @('1.1', '2.3')) @{ RouteStyle = $style }
	}
}
foreach ($q in @(@(1.79, 2, 1), @(1.81, 2, 1), @(3.19, 4, 4), @(3.21, 4, 4))) {
	Add-Case "turn, sides of $($q[1]) and $($q[2]) in, shifted $($q[0])" @(@(10, 10, $q[1], $q[2], 'points'), @((10 + $q[0]), 20, $q[1], $q[2], 'points')) @(, @('1.3', '2.1')) @{ RouteStyle = 6 }
}
# A process and a decision with the page settings of the US and the metric flowchart template.
$us = @{ RouteStyle = 6; AvenueSizeX = 0.5; AvenueSizeY = 0.5; BlockSizeX = 0.375; BlockSizeY = 0.375 }
$metric = @{ RouteStyle = 6; AvenueSizeX = 0.59055; AvenueSizeY = 0.59055 }
foreach ($q in @(@('US', $us, 1, 0.75), @('metric', $metric, 0.98425, 0.59055))) {
	$size = @($q[2], $q[3], 'points')
	Add-Case "flowchart $($q[0]): down" @((@(3, 8) + $size), (@(3.4, 4.6) + $size)) (Repeat 1 2 1) $q[1]
	Add-Case "flowchart $($q[0]): up" @((@(3, 4) + $size), (@(2.7, 7.4) + $size)) (Repeat 1 2 1) $q[1]
	Add-Case "flowchart $($q[0]): right" @((@(2, 5) + $size), (@(5.8, 5.25) + $size)) (Repeat 1 2 1) $q[1]
	Add-Case "flowchart $($q[0]): left" @((@(6, 5) + $size), (@(2.8, 5.25) + $size)) (Repeat 1 2 1) $q[1]
	Add-Case "flowchart $($q[0]): corner" @((@(2, 8) + $size), (@(5.8, 4.9) + $size)) (Repeat 1 2 1) $q[1]
}
# One end on a point, the other on the whole shape.
foreach ($style in 0, 3, 6) {
	foreach ($shift in 0.2, 0.8, 1.6) {
		Add-Case "point to shape, style $style, shifted $shift" (& $beside $shift 1.2 @('points') @('points')) @(, @('1.2', '2')) @{ RouteStyle = $style }
		Add-Case "shape to point, style $style, shifted $shift" (& $beside $shift 1.2 @('points') @('points')) @(, @('1', '2.4')) @{ RouteStyle = $style }
	}
}
# Page settings that are no multiples of each other: avenue, line, block.
foreach ($q in @(@(0.6, 0.17, 0.25), @(0.5, 0.15, 0.25), @(0.9, 0.2, 0.25), @(0.5, 0.125, 0.25), @(0.59, 0.125, 0.25), @(0.8, 0.15, 0.25), @(0.7, 0.05, 0.3), @(0.6, 0.17, 0.1))) {
	$set = @{ AvenueSizeX = $q[0]; AvenueSizeY = $q[0]; LineToLineX = $q[1]; LineToLineY = $q[1]; BlockSizeX = $q[2]; BlockSizeY = $q[2] }
	$tag = "avenue $($q[0]), lines $($q[1]), block $($q[2])"
	Add-Case "uneven lanes, $tag" (& $row 5 11) (& $rows 5) $set
	Add-Case "uneven lanes downwards, $tag" (& $row 5 -11) (& $rows 5) $set
	Add-Case "uneven lanes to the left, downwards, $tag" (& $back 5 -11) (& $backs 5) $set
	Add-Case "uneven flowchart lanes, $tag" (& $row 5 11) (& $rows 5) ($set + @{ RouteStyle = 5 })
	Add-Case "uneven flowchart lanes to the left, $tag" (& $back 5 11) (& $backs 5) ($set + @{ RouteStyle = 5 })
}
# Shapes that are closer than an avenue.
foreach ($gap in 0.15, 0.2, 0.26, 0.31, 0.32, 0.42) {
	foreach ($avenue in 0.375, 0.6) {
		Add-Case "short way of $gap, avenue $avenue" @(@(10, 10, 1, 1, 'points'), @((11 + $gap), 10.3, 1, 1, 'points')) @(, @('1.2', '2.4')) @{ AvenueSizeX = $avenue }
	}
}
foreach ($rise in 3.3, -3.3) {
	Add-Case "short lanes, $rise up" (@(0..2 | ForEach-Object { , @(10, (10 + 1.1 * $_), 1, 1, 'points'); , @(11.26, (10 + 1.1 * $_ + $rise), 1, 1, 'points') })) (& $rows 3)
}
# Not drawn like Visio yet, kept to show what is left.
Add-Case 'open: elbow of shapes that almost face each other' (& $beside 1 1.2 @() @()) (Repeat 1 2 1)
Add-Case 'open: second line of a shape and one with points' (& $beside 0.2 1.2 @('points') @()) (Repeat 1 2 2) @{ RouteStyle = 5 }
Add-Case 'open: flowchart, half past the shape above' @(@(10, 20, 1, 1), @(11.1, 15, 1, 1)) (Repeat 1 2 1) @{ RouteStyle = 6 }
Add-Case 'open: flowchart, close and past each other' @(@(10, 10, 1, 1, 'points'), @(11.2, 11.6, 1, 1, 'points')) @(, @('1.2', '2.4')) @{ RouteStyle = 5 }
Add-Case 'open: a free end past the side of a shape' @(, @(12, 5, 1, 1)) @(, @('10,9', '1')) @{ RouteStyle = 6 }

$results = [System.Collections.Generic.List[object]]::new()
try {
	$version = $app.Version + '.' + $app.Build
	$doc = $null
	$count = 0
	foreach ($case in $cases) {
		# A document of many pages gets slow, so each holds a few cases.
		if ($count++ % 8 -eq 0) {
			if ($doc) { $doc.Saved = $true; $doc.Close() }
			$doc = $app.Documents.Add('')
		}
		$page = $doc.Pages.Add()
		foreach ($cell in $defaults.Keys) {
			$value = if ($case.page.ContainsKey($cell)) { $case.page[$cell] } else { $defaults[$cell] }
			$page.PageSheet.CellsU($cell).FormulaU = [string]$value
		}
		$drawn = @()
		$shapes = @()
		foreach ($spec in $case.shapes) {
			$x, $y, $w, $h = [double[]]$spec[0..3]
			$extra = @($spec | Select-Object -Skip 4)
			$shape = $page.DrawRectangle($x - $w / 2, $y - $h / 2, $x + $w / 2, $y + $h / 2)
			foreach ($item in $extra) {
				if ($item -eq 'points') {
					[void]$shape.AddSection(7)
					foreach ($at in @(@('Width*0.5', '0'), @('Width', 'Height*0.5'), @('Width*0.5', 'Height'), @('0', 'Height*0.5'))) {
						$index = $shape.AddRow(7, -2, 153)
						$shape.CellsSRC(7, $index, 0).FormulaU = $at[0]
						$shape.CellsSRC(7, $index, 1).FormulaU = $at[1]
					}
				} elseif ($item -eq 'block') { $shape.CellsU('ObjType').FormulaU = '1' }
				else { $shape.CellsU('Angle').FormulaU = "$item rad" }
			}
			$drawn += $shape
			$shapes += ($spec | ForEach-Object { [string]$_ }) -join ' '
		}
		$connectors = @()
		foreach ($ends in $case.connectors) {
			$connector = $page.Drop($app.ConnectorToolDataObject, 0, 0)
			foreach ($side in 0, 1) {
				$end = [string]$ends[$side]
				$prefix = @('Begin', 'End')[$side]
				if ($end.Contains(',')) {
					$connector.CellsU("${prefix}X").ResultIU = [double]$end.Split(',')[0]
					$connector.CellsU("${prefix}Y").ResultIU = [double]$end.Split(',')[1]
				} else {
					$target = $drawn[[int]$end.Split('.')[0] - 1]
					$cell = if ($end.Contains('.')) { $target.CellsSRC(7, [int]$end.Split('.')[1] - 1, 0) } else { $target.CellsU('PinX') }
					$connector.CellsU("${prefix}X").GlueTo($cell)
				}
			}
			$connectors += $connector
		}
		$routes = @()
		foreach ($connector in $connectors) {
			$px = $connector.CellsU('PinX').ResultIU - $connector.CellsU('LocPinX').ResultIU
			$py = $connector.CellsU('PinY').ResultIU - $connector.CellsU('LocPinY').ResultIU
			$points = @()
			for ($r = 1; $r -lt $connector.RowCount(10); $r++) {
				$points += '{0:0.#####},{1:0.#####}' -f ($px + $connector.CellsSRC(10, $r, 0).ResultIU), ($py + $connector.CellsSRC(10, $r, 1).ResultIU)
			}
			$routes += $points -join ' '
		}
		$results.Add([ordered]@{ name = $case.name; page = $case.page; shapes = $shapes; connectors = @($case.connectors | ForEach-Object { "$($_[0]) $($_[1])" }); routes = $routes })
	}
	$path = Join-Path $out 'connector-lanes.json'
	[ordered]@{ version = $version; cases = $results } | ConvertTo-Json -Depth 8 -Compress | Set-Content -NoNewline -Encoding utf8 $path
	"Recorded $($results.Count) cases in $path."
} finally {
	foreach ($d in @($app.Documents)) { $d.Saved = $true }
	$app.Quit()
}
