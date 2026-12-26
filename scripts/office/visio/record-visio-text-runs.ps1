# Owned native references for typing over part of a formatted text: whole runs, whole paragraphs and
# paragraph breaks, on a local shape and on an instance of a master holding the same text. No window,
# clipboard or keystrokes: `Characters.Text` replaces a selection as typing over it does.
param([Parameter(Mandatory = $true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $OutputDirectory | Out-Null
$out = (Resolve-Path $OutputDirectory).Path
$app = New-Object -ComObject Visio.InvisibleApp
$document = $null
try {
	$app.AlertResponse = 7
	$app.EventsEnabled = 0
	$document = $app.Documents.Add('')
	# abCD / EFgh / ij / kL: CD italic, the breaks bold, EF underlined, L small caps with the text's
	# end; paragraphs left, right, right, centred.
	$specs = @(
		@{ start = 2; end = 4; text = '' }, @{ start = 1; end = 4; text = 'XYZ' },
		@{ start = 1; end = 1; text = "`n" }, @{ start = 4; end = 5; text = '' },
		@{ start = 3; end = 6; text = 'Q' }, @{ start = 0; end = 4; text = '' },
		@{ start = 0; end = 15; text = 'New' }, @{ start = 5; end = 9; text = '' },
		@{ start = 0; end = 10; text = 'Z' }, @{ start = 2; end = 2; text = 'X' },
		@{ start = 4; end = 4; text = "`nNew" }, @{ start = 5; end = 5; text = 'N' },
		@{ start = 5; end = 5; text = "N`n" }, @{ start = 9; end = 10; text = '' },
		@{ start = 15; end = 15; text = "`nlast" }, @{ start = 0; end = 15; text = '' },
		@{ start = 4; end = 5; text = ' ' }, @{ start = 2; end = 9; text = "one`ntwo`nthree" },
		@{ start = 2; end = 7; text = "one`ntwo" }, @{ start = 14; end = 15; text = '' },
		@{ start = 14; end = 15; text = 'M' }, @{ start = 13; end = 15; text = 'M' },
		@{ start = 9; end = 15; text = '' }, @{ start = 9; end = 13; text = "`n" },
		@{ start = 10; end = 13; text = '' }, @{ start = 5; end = 10; text = '' },
		@{ start = 4; end = 9; text = '' }, @{ start = 0; end = 5; text = '' }
	)
	function Set-Rich($shape) {
		$shape.Text = "abCD`nEFgh`nij`nkL"
		$shape.CellsU('Char.Style').FormulaU = '0'
		$shape.CellsU('Para.HorzAlign').FormulaU = '0'
		$range = $shape.Characters; $range.Begin = 2; $range.End = 4; $range.CharProps(2) = 2
		$range = $shape.Characters; $range.Begin = 4; $range.End = 5; $range.CharProps(2) = 1
		$range = $shape.Characters; $range.Begin = 5; $range.End = 7; $range.CharProps(2) = 4
		$range = $shape.Characters; $range.Begin = 9; $range.End = 10; $range.CharProps(2) = 1
		$range = $shape.Characters; $range.Begin = 14; $range.End = 16; $range.CharProps(2) = 8
		$range = $shape.Characters; $range.Begin = 5; $range.End = 12; $range.ParaProps(6) = 2
		$range = $shape.Characters; $range.Begin = 13; $range.End = 15; $range.ParaProps(6) = 1
	}
	$first = $document.Pages.Item(1)
	$seed = $first.DrawRectangle(1, 1, 3, 2)
	Set-Rich $seed
	$master = $document.Drop($seed, 0, 0)
	$seed.Delete()
	$cases = @()
	foreach ($kind in @('local', 'instance')) {
		foreach ($spec in $specs) {
			$page = if ($cases.Count -eq 0) { $first } else { $document.Pages.Add() }
			if ($kind -eq 'local') { $shape = $page.DrawRectangle(1, 1, 3, 2); Set-Rich $shape }
			else { $shape = $page.Drop($master, 2, 2) }
			$cases += [ordered]@{ kind = $kind; pageId = [string]$page.ID; shapeId = [string]$shape.ID; expectedText = [string]$shape.Text; range = $spec }
		}
	}
	$document.SaveAs((Join-Path $out 'original.vsdx')) | Out-Null
	foreach ($case in $cases) {
		$shape = $document.Pages.ItemFromID([int]$case.pageId).Shapes.ItemFromID([int]$case.shapeId)
		$range = $shape.Characters
		$range.Begin = $case.range.start; $range.End = $case.range.end; $range.Text = $case.range.text
		$case.text = [string]$shape.Text
	}
	$document.SaveAs((Join-Path $out 'native.vsdx')) | Out-Null
	[ordered]@{ version = $app.Version; cases = $cases } | ConvertTo-Json -Depth 6 |
		Set-Content -LiteralPath (Join-Path $out 'evidence.json') -Encoding utf8
}
finally {
	if ($document) { $document.Saved = $true; $document.Close() }
	$app.Quit()
	[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
}
"Recorded $($cases.Count) cases in $out."
