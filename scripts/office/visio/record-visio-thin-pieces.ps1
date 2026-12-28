#requires -Version 7
# How many shapes Visio's Fragment and Trim make where outlines nearly touch.
# Writes src/core/visio/__fixtures__/operations-thin-native.json when given that path.
param([Parameter(Mandatory)][string]$Output)
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject Visio.InvisibleApp
$doc = $null
try {
	$app.AlertResponse = 7
	$app.EventsEnabled = 0
	$doc = $app.Documents.Add('')
	$page = $doc.Pages.Item(1)
	function Measure-Operation([string]$Operation, [scriptblock]$Draw) {
		while ($page.Shapes.Count) { $page.Shapes.Item(1).Delete() }
		[void](& $Draw)
		$selection = $page.CreateSelection(0)
		for ($i = 1; $i -le $page.Shapes.Count; $i++) { $selection.Select($page.Shapes.Item($i), 2) }
		[void]$selection.$Operation()
		$page.Shapes.Count
	}
	# Two rectangles side by side that overlap by `by`: [width, height, by, Fragment, Trim].
	$overlap = foreach ($size in @(1, 1), @(4, 0.1), @(4, 1), @(4, 4), @(0.5, 3)) {
		foreach ($part in 0.00003, 0.00008, 0.00015, 0.0005, 0.005) {
			[double]$w, [double]$h = $size
			$by = $part * [Math]::Min($w, $h)
			$draw = { $page.DrawRectangle(1, 1, 1 + $w, 1 + $h); $page.DrawRectangle(1 + $w - $by, 1, 1 + 2 * $w - $by, 1 + $h) }
			, @($w, $h, $by, (Measure-Operation 'Fragment' $draw), (Measure-Operation 'Trim' $draw))
		}
	}
	# An ellipse in its rectangle, cut `up` above the middle: [half width, half height, up, Fragment, Trim].
	$tangent = foreach ($size in @(0.5, 0.125), @(0.5, 0.5), @(2, 2), @(2, 0.2), @(0.2, 2)) {
		foreach ($part in 0.005, 0.03, 0.1) {
			$a, $b = $size
			$up = $part * $b
			$draw = {
				$page.DrawRectangle(1, 1, 1 + 2 * $a, 1 + 2 * $b); $page.DrawOval(1, 1, 1 + 2 * $a, 1 + 2 * $b)
				$page.DrawLine(0.5, 1 + $b + $up, 1.5 + 2 * $a, 1 + $b + $up)
			}
			, @($a, $b, $up, (Measure-Operation 'Fragment' $draw), (Measure-Operation 'Trim' $draw))
		}
	}
	[ordered]@{ application = 'Visio 16.0'; overlap = $overlap; tangent = $tangent } |
		ConvertTo-Json -Depth 5 | Set-Content -Path $Output -Encoding utf8NoBOM
} finally {
	if ($doc) { $doc.Saved = $true; $doc.Close() }
	$app.Quit()
	[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
