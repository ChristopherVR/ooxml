<#
.SYNOPSIS
Records what Visio's Operations commands (Developer > Operations) make of pairs of shapes.

.DESCRIPTION
Draws one page per case into operations-original.vsdx. For each operation it opens that drawing
again, selects all shapes of every page from the back to the front, runs the operation through the
documented Selection methods and saves the result as operations-<operation>.vsdx. With -Compare it
exports each page of two drawings of the same pages at the same size instead, to compare them.
Only documented automation is used; no Visio that was already open is touched.
#>
param(
	[Parameter(Mandatory)][string]$OutputDirectory,
	[string[]]$Compare
)
$ErrorActionPreference = 'Stop'
$OutputDirectory = (Resolve-Path $OutputDirectory).Path
$app = New-Object -ComObject Visio.InvisibleApp
$doc = $null
function Save-As([string]$path) {
	if (Test-Path $path) { Remove-Item $path }
	[void]$doc.SaveAs($path)
}
try {
	$app.AlertResponse = 7
	if ($Compare) {
		foreach ($file in $Compare) {
			$doc = $app.Documents.OpenEx($file, 2 + 8 + 128)
			$base = [IO.Path]::GetFileNameWithoutExtension($file)
			foreach ($page in $doc.Pages) {
				# A frame of one size on every page keeps the exports of both drawings alike.
				$frame = $page.DrawRectangle(-1, -1, 8, 8)
				$frame.CellsU('FillPattern').FormulaU = '0'
				$page.Export("$OutputDirectory\$base-$($page.Name).png")
			}
			$doc.Saved = $true; $doc.Close(); $doc = $null
		}
		return
	}
	$doc = $app.Documents.Add('')
	$doc.Creator = 'Test User'
	$poly = { param($p, [double[]]$points) $p.DrawPolyline($points, 0) }
	$cases = [ordered]@{
		squares = { param($p) $a = $p.DrawRectangle(1, 1, 3, 3); $a.Text = 'First'; $a.CellsU('FillForegnd').FormulaU = 'RGB(255,0,0)'; $a.CellsU('LineColor').FormulaU = 'RGB(0,128,0)'; $a.CellsU('LineWeight').FormulaU = '3 pt'; $a.CellsU('Char.Size').FormulaU = '18 pt'; $b = $p.DrawRectangle(2, 2, 4, 4); $b.Text = 'Second'; $b.CellsU('FillForegnd').FormulaU = 'RGB(0,0,255)' }
		circle = { param($p) $p.DrawRectangle(1, 1, 3, 3); $p.DrawOval(2, 2, 4, 4) }
		ovals = { param($p) $p.DrawOval(1, 1, 3, 3); $p.DrawOval(2, 1, 4, 2.5) }
		inside = { param($p) $p.DrawRectangle(1, 1, 4, 4); $p.DrawRectangle(2, 2, 3, 3) }
		apart = { param($p) $p.DrawRectangle(1, 1, 2, 2); $p.DrawRectangle(3, 1, 4, 2) }
		three = { param($p) $p.DrawRectangle(1, 1, 3, 3); $p.DrawRectangle(2, 1, 4, 3); $p.DrawRectangle(2.5, 2, 3.5, 5) }
		turned = { param($p) $a = $p.DrawRectangle(1, 1, 3, 3); $a.CellsU('Angle').FormulaU = '30 deg'; $p.DrawRectangle(2, 2, 4, 4) }
		edge = { param($p) $p.DrawRectangle(1, 1, 2, 2); $p.DrawRectangle(2, 1, 3, 2) }
		corner = { param($p) $p.DrawRectangle(1, 1, 2, 2); $p.DrawRectangle(2, 2, 3, 3) }
		touching = { param($p) $p.DrawRectangle(1, 1, 3, 3); $p.DrawOval(3, 1, 5, 3) }
		frame = { param($p) $p.DrawRectangle(1, 1, 5, 2); $p.DrawRectangle(1, 4, 5, 5); $p.DrawRectangle(1, 1.5, 2, 4.5); $p.DrawRectangle(4, 1.5, 5, 4.5) }
		star = { param($p) & $poly $p (1, 1, 2, 4, 3, 1, 0.5, 3, 3.5, 3, 1, 1); $p.DrawRectangle(5, 1, 6, 2) }
		flipped = { param($p) $a = & $poly $p (1, 1, 3, 1, 1, 3, 1, 1); $a.CellsU('FlipX').FormulaU = 'TRUE'; $a.CellsU('Angle').FormulaU = '20 deg'; $p.DrawRectangle(2, 2, 4, 4) }
		slanted = { param($p) $a = $p.DrawOval(1, 1, 4, 3); $a.CellsU('Angle').FormulaU = '30 deg'; $p.DrawRectangle(2, 2, 5, 5) }
		rounded = { param($p) $a = $p.DrawRectangle(1, 1, 3, 3); $a.CellsU('Rounding').FormulaU = '0.25 in'; $p.DrawRectangle(2, 2, 4, 4) }
		group = { param($p) $a = $p.DrawRectangle(1, 1, 2, 2); $b = $p.DrawRectangle(3, 1, 4, 2); $s = $p.CreateSelection(0); $s.Select($a, 2); $s.Select($b, 2); [void]$s.Group(); $p.DrawRectangle(1.5, 0.5, 3.5, 1.5) }
		unfilled = { param($p) $a = $p.DrawRectangle(1, 1, 3, 3); $a.CellsU('Geometry1.NoFill').FormulaU = 'TRUE'; $p.DrawRectangle(2, 2, 4, 4) }
		hidden = { param($p) $a = $p.DrawRectangle(1, 1, 3, 3); $a.CellsU('Geometry1.NoShow').FormulaU = 'TRUE'; $p.DrawRectangle(2, 2, 4, 4) }
		line = { param($p) $p.DrawRectangle(1, 1, 3, 3); $p.DrawLine(0, 2, 4, 2) }
		loose = { param($p) $p.DrawRectangle(1, 1, 3, 3); $p.DrawLine(2, 2, 4, 2) }
		lines = { param($p) $p.DrawLine(0, 1, 4, 1); $p.DrawLine(0, 3, 4, 3); $p.DrawLine(1, 0, 1, 4); $p.DrawLine(3, 0, 3, 4) }
		chain = { param($p) $p.DrawLine(1, 1, 3, 3); $p.DrawLine(3, 3, 5, 1) }
		halves = { param($p) & $poly $p (1, 1, 1, 3, 3, 3); & $poly $p (3, 3, 3, 1, 1, 1) }
		angle = { param($p) & $poly $p (1, 1, 4, 1, 4, 2, 2, 2, 2, 4, 1, 4, 1, 1); & $poly $p (5, 1, 7, 1, 7, 3) }
		arc = { param($p) $p.DrawCircularArc(2, 2, 1, 0, 1.5); $p.DrawOval(4, 1, 6, 3) }
	}
	$first = $true
	foreach ($name in $cases.Keys) {
		$page = if ($first) { $doc.Pages.Item(1) } else { $doc.Pages.Add() }
		$first = $false
		$page.Name = $name
		[void](& $cases[$name] $page)
	}
	$original = "$OutputDirectory\operations-original.vsdx"
	Save-As $original
	$doc.Close(); $doc = $null
	foreach ($operation in 'Union', 'Combine', 'Fragment', 'Intersect', 'Subtract', 'Join', 'Trim', 'Offset') {
		$doc = $app.Documents.OpenEx($original, 2 + 8 + 128)
		foreach ($page in $doc.Pages) {
			$selection = $page.CreateSelection(0)
			for ($i = 1; $i -le $page.Shapes.Count; $i++) { $selection.Select($page.Shapes.Item($i), 2) }
			if ($operation -eq 'Offset') { $selection.Offset(0.25) } else { $selection.$operation() }
		}
		Save-As "$OutputDirectory\operations-$($operation.ToLower()).vsdx"
		$doc.Saved = $true; $doc.Close(); $doc = $null
	}
} finally {
	if ($doc) { $doc.Saved = $true; $doc.Close() }
	$app.Quit()
	[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
