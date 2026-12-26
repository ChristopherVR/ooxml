# Records what Excel does where nothing published says it: the panes Freeze Panes makes in a
# scrolled window and how edits move them, the row and column order of value, custom-list and
# left-to-right sorts, the rows filter criteria leave, and the colour a tinted theme colour has.
# Writes excel-view-behaviour.json and excel-view-behaviour.xlsx (one sheet per sort and filter).
# Runs in an Excel of its own beside one the user has open, and changes no option of it.
param([Parameter(Mandatory)][string]$OutDir, [string]$Only = 'freeze,tint,sort,filter')
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '../../../src/core/scripts/xlsx/excel-own-instance.ps1')
Add-Type -AssemblyName System.IO.Compression.FileSystem
$parts = $Only.Split(',')
$own = Start-OwnExcel
$excel = $own.App
$json = Join-Path $OutDir 'excel-view-behaviour.json'
$out = [ordered]@{ excel = "$($excel.Version) build $($excel.Build)" }
if (Test-Path $json) {
	$old = Get-Content -Raw $json | ConvertFrom-Json -AsHashtable
	foreach ($key in $old.Keys) { if ($key -ne 'excel') { $out[$key] = $old[$key] } }
}

function Read-SheetViews([string]$path) {
	$zip = [IO.Compression.ZipFile]::OpenRead($path)
	try {
		$reader = New-Object IO.StreamReader($zip.GetEntry('xl/worksheets/sheet1.xml').Open())
		$xml = $reader.ReadToEnd(); $reader.Close()
		return ([regex]::Match($xml, '<sheetViews>.*?</sheetViews>')).Value -replace ' xr:uid="[^"]*"', ''
	} finally { $zip.Dispose() }
}

$script:temp = Join-Path $OutDir 'tmp.xlsx'
function Save-Views($wb) {
	Remove-Item $script:temp -ErrorAction SilentlyContinue
	$wb.SaveCopyAs($script:temp)
	$xml = Read-SheetViews $script:temp
	Remove-Item $script:temp
	return $xml
}

function Record-Freeze {
	$result = [ordered]@{}
	$cases = @(
		@('inside', 50, 4, 'F55'), @('first-cell', 50, 4, 'D50'), @('first-column', 50, 4, 'D55'),
		@('first-row', 50, 4, 'F50'), @('above-left', 50, 4, 'A1'), @('above', 50, 4, 'F10'),
		@('left', 50, 4, 'B55'), @('below', 50, 4, 'F500'), @('right', 50, 4, 'CA55'),
		@('below-right', 50, 4, 'CA500'), @('home-first-cell', 1, 1, 'A1'), @('home-below', 1, 1, 'C500')
	)
	foreach ($case in $cases) {
		$wb = $excel.Workbooks.Add(-4167)
		$window = $wb.Windows.Item(1)
		$ws = $wb.Worksheets.Item(1)
		[void]$ws.Range($case[3]).Select()
		$window.ScrollRow = $case[1]; $window.ScrollColumn = $case[2]
		$visible = $window.VisibleRange.Address($false, $false)
		$window.FreezePanes = $true
		$result[$case[0]] = [ordered]@{ cell = $case[3]; visible = $visible; splitRow = $window.SplitRow
			splitColumn = $window.SplitColumn; frozen = [bool]$window.FreezePanes; xml = Save-Views $wb }
		$wb.Close($false)
	}
	$edits = @(
		@('insert-above', '10:11', $true), @('insert-first', '50:51', $true),
		@('insert-inside', '52:52', $true), @('insert-last', '54:54', $true),
		@('insert-after', '55:55', $true), @('insert-below', '80:80', $true),
		@('delete-above', '10:11', $false), @('delete-across', '48:51', $false),
		@('delete-inside', '52:52', $false), @('delete-all', '50:54', $false),
		@('delete-over', '40:60', $false),
		@('insert-columns-left', 'B:B', $true), @('insert-columns-inside', 'E:E', $true),
		@('home-delete-some', '1:1', $false, 'C4'), @('home-delete-all', '1:3', $false, 'C4'), @('home-delete-over', '1:8', $false, 'C4'),
		@('home-rows-delete-all', '1:3', $false, 'A4'), @('home-insert-first', '1:2', $true, 'C4'), @('home-insert-boundary', '4:4', $true, 'C4'),
		@('delete-columns-left', 'B:B', $false), @('delete-columns-across', 'C:D', $false)
	)
	foreach ($edit in $edits) {
		$wb = $excel.Workbooks.Add(-4167)
		$window = $wb.Windows.Item(1)
		$ws = $wb.Worksheets.Item(1)
		if ($edit.Count -gt 3) { [void]$ws.Range($edit[3]).Select() }
		else { [void]$ws.Range('F55').Select(); $window.ScrollRow = 50; $window.ScrollColumn = 4 }
		$window.FreezePanes = $true
		$before = Save-Views $wb
		$range = $ws.Range($edit[1])
		if ($edit[2]) { [void]$range.Insert() } else { [void]$range.Delete() }
		$result[$edit[0]] = [ordered]@{ range = $edit[1]; splitRow = $window.SplitRow; splitColumn = $window.SplitColumn
			before = $before; xml = Save-Views $wb }
		$wb.Close($false)
	}
	return $result
}

function Record-Tint {
	$wb = $excel.Workbooks.Add(-4167)
	$ws = $wb.Worksheets.Item(1)
	$result = @()
	[double[]]$tints = @(-0.9, -0.75, -0.5, -0.499984740745262, -0.35, -0.249977111117893, -0.15, -0.0999786370433668, -0.05, 0.0,
		0.0499893185216834, 0.15, 0.249977111117893, 0.349986266670736, 0.399975585192419, 0.499984740745262, 0.599993896298105, 0.7, 0.799981688894314, 0.9)
	for ($theme = 1; $theme -le 12; $theme++) {
		for ($t = 0; $t -lt $tints.Count; $t++) {
			$cell = $ws.Cells.Item($t + 1, $theme)
			$cell.Interior.ThemeColor = $theme
			$cell.Interior.TintAndShade = $tints[$t]
			$bgr = [int]$cell.Interior.Color
			$rgb = '{0:X2}{1:X2}{2:X2}' -f ($bgr -band 255), (($bgr -shr 8) -band 255), (($bgr -shr 16) -band 255)
			$result += , @($theme, [double]$cell.Interior.TintAndShade, $rgb)
		}
	}
	$wb.Close($false)
	return $result
}

function Set-Text($ws, [int]$row, [int]$col, $value) {
	$cell = $ws.Cells.Item($row, $col)
	if ($null -eq $value) { return }
	if ($value -is [string] -and $value.StartsWith("'")) { $cell.NumberFormat = '@'; $cell.Formula = $value.Substring(1) }
	else { $cell.Formula = [string]$value }
}

$MIXED = @('10', 'apple', '=TRUE', $null, '-3', 'Apple', '=NA()', "'10", 'banana', '=FALSE', '2.5', '=1/0', '="1"&"0"', 'apple pie', '10', '=""', '45000', "'2", 'High', '*')
$LEVELS = @('Low', 'high', 'Other', 'Medium', $null, 'High', '7', 'another', 'medium', 'Low', '=NA()', '=TRUE')

function Record-Sorts($book) {
	$result = [ordered]@{}
	$cases = @(
		@{ name = 'value-asc'; data = $MIXED; order = 1 }, @{ name = 'value-desc'; data = $MIXED; order = 2 },
		@{ name = 'value-case-asc'; data = $MIXED; order = 1; case = $true }, @{ name = 'value-case-desc'; data = $MIXED; order = 2; case = $true },
		@{ name = 'list-asc'; data = $LEVELS; order = 1; list = 'High,Medium,Low' }, @{ name = 'list-desc'; data = $LEVELS; order = 2; list = 'High,Medium,Low' },
		@{ name = 'list-case-asc'; data = $LEVELS; order = 1; list = 'High,Medium,Low'; case = $true },
		@{ name = 'value-numbers-asc'; data = $MIXED; order = 1; option = 1 }, @{ name = 'value-hidden-asc'; data = $MIXED; order = 1; hide = @(3, 8, 9) }
	)
	foreach ($across in @($false, $true)) {
		foreach ($case in $cases) {
			$name = $(if ($across) { 'across-' } else { 'down-' }) + $case.name
			$ws = $book.Worksheets.Add([Reflection.Missing]::Value, $book.Worksheets.Item($book.Worksheets.Count))
			$ws.Name = $name
			$n = $case.data.Count
			for ($i = 0; $i -lt $n; $i++) {
				if ($across) { Set-Text $ws 1 ($i + 1) ($i + 1); Set-Text $ws 2 ($i + 1) $case.data[$i] }
				else { Set-Text $ws ($i + 1) 1 ($i + 1); Set-Text $ws ($i + 1) 2 $case.data[$i] }
			}
			foreach ($h in @($case.hide | Where-Object { $_ })) { if ($across) { $ws.Columns.Item($h).Hidden = $true } else { $ws.Rows.Item($h).Hidden = $true } }
			# A range that is the result of an `if` arrives as its cells.
			if ($across) { $range = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item(2, $n)); $key = $range.Rows.Item(2) }
			else { $range = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($n, 2)); $key = $range.Columns.Item(2) }
			$ws.Sort.SortFields.Clear()
			$missing = [Reflection.Missing]::Value
			$list = if ($case.list) { $case.list } else { $missing }
			$option = if ($case.option) { $case.option } else { 0 }
			[void]$ws.Sort.SortFields.Add($key, 0, $case.order, $list, $option)
			$ws.Sort.SetRange($range)
			$ws.Sort.Header = 2
			$ws.Sort.MatchCase = [bool]$case.case
			$ws.Sort.Orientation = $(if ($across) { 2 } else { 1 })
			$ws.Sort.Apply()
			$ids = @(1..$n | ForEach-Object { $v = if ($across) { $ws.Cells.Item(1, $_).Value2 } else { $ws.Cells.Item($_, 1).Value2 }; [int]$v })
			$result[$name] = $ids
		}
	}
	return $result
}

$NUMBERS = @('10', '3', '7', $null, '-3', '10', '25', "'99", '0', '7', '1.5', 'text')
$WORDS = @("$([char]0xe9)clair", 'eclair', 'zebra', 'Zed', 'co-op', 'coop', 'co', 'cop', '_x', 'eel', "$([char]0xe9)t$([char]0xe9)", 'E')

function Record-Filters($book) {
	$result = [ordered]@{}
	$cases = @(
		@('equal-number', '=10'), @('not-number', '<>10'), @('greater', '>2.5'), @('greater-equal', '>=10'), @('less', '<10'), @('less-equal', '<=2.5'),
		@('between', '>=0', 1, '<=100'), @('outside', '<0', 2, '>100'), @('equal-text', '=apple'), @('not-text', '<>apple'),
		@('begins', '=app*'), @('not-begins', '<>app*'), @('contains', '=*an*'), @('ends', '=*pie'), @('one-character', '=appl?'), @('asterisk', '=~*'),
		@('blank', '='), @('not-blank', '<>'), @('text-greater', '>b'), @('text-less-equal', '<=apple'), @('equal-true', '=TRUE'), @('equal-error', '=#N/A'),
		@('top-3', '3', 3), @('bottom-3', '3', 4), @('top-40-percent', '40', 5), @('bottom-40-percent', '40', 6),
		@('above-average', 33, 11), @('below-average', 34, 11),
		@('equal-number-or', '=10', 2, '>100'), @('equal-text-or', '=apple', 2, '>100'), @('equal-true-or', '=TRUE', 2, '>100'),
		@('equal-error-or', '=#N/A', 2, '>100'), @('blank-or', '=', 2, '>100'), @('not-true', '<>TRUE'), @('not-error', '<>#N/A'),
		@('true-greater', '>FALSE'), @('text-greater-wild', '>app*'), @('not-both', '<>10', 1, '<>apple'), @('not-blank-less', '<>', 1, '<10'),
		@('text-less-wild', '<app*'), @('text-greater-equal-wild', '>=app*'), @('text-less-equal-wild', '<=app*'),
		@('number-wild', '=1*'), @('not-number-wild', '<>1*'), @('any', '=*'), @('not-any', '<>*'),
		@('words-greater-e', '>e'), @('words-greater-z', '>z'), @('words-less-hyphen', '<co-op'), @('words-greater-hyphen', '>co-op'), @('words-less-equal-accent', "<=$([char]0xe9)clair"),
		@('list', @('10', 'apple'), 7), @('list-blank', @('=', 'banana'), 7), @('list-true', @('TRUE', '#N/A'), 7)
	)
	foreach ($case in $cases) {
		# Excel refuses to rank or average a column that holds errors.
		$data = if ($case[0] -match '^(top|bottom)-|average$') { $NUMBERS } elseif ($case[0] -like 'words-*') { $WORDS } else { $MIXED }
		$ws = $book.Worksheets.Add([Reflection.Missing]::Value, $book.Worksheets.Item($book.Worksheets.Count))
		$ws.Name = "filter-$($case[0])"
		Set-Text $ws 1 1 'Id'; Set-Text $ws 1 2 'Value'
		for ($i = 0; $i -lt $data.Count; $i++) { Set-Text $ws ($i + 2) 1 ($i + 1); Set-Text $ws ($i + 2) 2 $data[$i] }
		$range = $ws.Range("A1:B$($data.Count + 1)")
		$one = if ($case[1] -is [array]) { [object[]]$case[1] } else { $case[1] }
		if ($case.Count -gt 3) { [void]$range.AutoFilter(2, $one, $case[2], $case[3]) }
		elseif ($case.Count -gt 2) { [void]$range.AutoFilter(2, $one, $case[2]) }
		else { [void]$range.AutoFilter(2, $one) }
		$result[$case[0]] = @(1..$data.Count | Where-Object { -not $ws.Rows.Item($_ + 1).Hidden })
	}
	return $result
}

try {
	if ($parts -contains 'freeze') { $out['freeze'] = Record-Freeze; $out | ConvertTo-Json -Depth 6 -Compress | Set-Content $json }
	if ($parts -contains 'tint') { $out['tint'] = Record-Tint; $out | ConvertTo-Json -Depth 6 -Compress | Set-Content $json }
	if ($parts -contains 'sort' -or $parts -contains 'filter') {
		$book = $excel.Workbooks.Add(-4167)
		if ($parts -contains 'sort') { $out['sort'] = Record-Sorts $book }
		if ($parts -contains 'filter') { $out['filter'] = Record-Filters $book }
		[void]$book.Worksheets.Item(1).Delete()
		$book.Author = 'Fixture Author'
		$file = Join-Path $OutDir 'excel-view-behaviour.xlsx'
		Remove-Item $file -ErrorAction SilentlyContinue
		$book.SaveAs($file, 51)
		$book.Close($false)
	}
	$out | ConvertTo-Json -Depth 6 -Compress | Set-Content $json
} catch { Write-Host $_.ScriptStackTrace; throw } finally { Stop-OwnExcel $own }
