# Records Delete > Shift Cells Up on a sheet with active filter criteria where the deleted rows also
# hold something else: a table, a PivotTable, merged cells, an array formula, collapsed or hidden
# rows, a protected sheet, or a selection of several areas. The sheet is that of
# record-xlsx-filter-shift-up.ps1: six filter rows in B2:D7 with "Hide" in rows 4 and 6, every
# other cell holds its row. `rows` are the rows that came to rows 1 to 15 in columns C and AA (0 is
# an empty cell), so the two differ where Excel moved the selection's columns only.
param([Parameter(Mandatory)][string]$OutDir)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '../../../src/core/scripts/xlsx/excel-own-instance.ps1')
$columns = @('A', 'B', 'C', 'D', 'E', 'AA')
$table = { param($ws, $ref) $ws.Range($ref).Value2 = 'x'; [void]$ws.ListObjects.Add(1, $ws.Range($ref), $null, 1) }
$filtered = {
	param($ws, $ref)
	$range = $ws.Range($ref)
	$range.Value2 = 'x'; $range.Cells.Item(3, 1).Value2 = 'y'
	[void]$ws.ListObjects.Add(1, $range, $null, 1); [void]$range.AutoFilter(1, '=x')
}
$pivot = {
	param($ws, $at)
	$source = $ws.Parent.Worksheets.Add([Reflection.Missing]::Value, $ws)
	$source.Name = 'Src'
	$row = 1
	foreach ($line in @('Name', 'N'), @('a', '1'), @('b', '2')) { $source.Range("A$row").Formula = $line[0]; $source.Range("B$row").Formula = $line[1]; $row++ }
	$report = $ws.Parent.PivotCaches().Create(1, 'Src!R1C1:R3C2').CreatePivotTable($ws.Range($at), 'P')
	$report.PivotFields('Name').Orientation = 1
	[void]$report.AddDataField($report.PivotFields('N'))
}
$merge = { param($ws, $ref) [void]$ws.Range($ref).Merge() }
$array = { param($ws, $ref) $ws.Range($ref).FormulaArray = '=ROW(A1:A4)' }
$hide = { param($ws, $ref) $ws.Range($ref).EntireRow.Hidden = $true }
$collapse = { param($ws, $ref) [void]$ws.Range($ref).EntireRow.Group(); $ws.Outline.ShowLevels(1) | Out-Null }
$guard = {
	param($ws, $mode)
	if ($mode -like '*unlocked*') { $ws.Range('C5:C6').Locked = $false }
	if ($mode -like '*whole*') { $ws.Range('5:6').Locked = $false }
	$ws.Protect('', $true, $true, $true, $false, $false, $false, $false, $false, $false, $false, $false, ($mode -like 'rows*'))
}
# name, what to add, where, what to delete, whether the criteria are those of a table instead.
$cases = @(
	@('table-beside', $table, 'G4:H8', 'C5:C6'), @('table-beside-one', $table, 'G4:H8', 'C5'),
	@('table-header', $table, 'G4:H8', 'C3:C5'), @('table-whole', $table, 'G5:H7', 'C5:C9'), @('table-body', $table, 'G4:H8', 'C5:C9'),
	@('table-below', $table, 'G10:H13', 'C5'), @('table-selected', $table, 'G4:H8', 'G5:G6'),
	@('table-selected-whole', $table, 'G4:H8', 'G5:H6'), @('table-under-filter', $table, 'B10:D13', 'C12'),
	@('pivot-beside', $pivot, 'J4', 'C5:C6'), @('pivot-whole', $pivot, 'J5', 'C5:C9'), @('pivot-below', $pivot, 'J10', 'C5'),
	@('merge-beside', $merge, 'G4:G7', 'C5:C6'), @('merge-whole', $merge, 'G5:H6', 'C5:C6'), @('merge-top', $merge, 'G5:G8', 'C5'),
	@('merge-selected', $merge, 'C9:D10', 'C9'), @('array-beside', $array, 'G4:G7', 'C5'), @('array-whole', $array, 'G5:G8', 'C5:C9'),
	@('header-hidden', $hide, 'A2', 'C2:C4'), @('header-hidden-above', $hide, 'A2', 'A1:C3'), @('header-hidden-one', $hide, 'A2', 'C2'),
	@('header-hidden-right', $hide, 'A2', 'E1:E3'), @('header-hidden-body', $hide, 'A2', 'C3:C5'),
	@('collapsed', $collapse, 'A9:A10', 'C8:C12'),
	@('protected', $guard, 'locked', 'C5:C6'), @('protected-unlocked', $guard, 'unlocked', 'C5:C6'),
	@('protected-rows', $guard, 'rows', 'C5:C6'), @('protected-rows-unlocked', $guard, 'rows unlocked', 'C5:C6'),
	@('protected-rows-whole', $guard, 'rows whole', 'C5:C6'),
	@('areas-rows', $null, '', 'C3,C5:C6'), @('areas-columns', $null, '', 'C5,E5'), @('areas-far', $null, '', 'C9,E3'),
	@('table-filter-beside', $null, '', 'F5:F6', $true), @('table-filter-inside', $null, '', 'C5', $true),
	@('table-filter-below', $null, '', 'F9:F10', $true), @('table-filter-under', $null, '', 'C9', $true),
	@('table-filter-above', $null, '', 'C1', $true), @('table-filter-above-wide', $null, '', 'A1:E1', $true),
	@('table-filter-across', $null, '', 'F1:F3', $true), @('table-filter-wide', $null, '', 'A5:F5', $true),
	@('table-filter-hidden', $null, '', 'F4', $true),
	@('across-part', $null, '', 'A1:C3'), @('across-inside', $null, '', 'C1:C3'), @('across-filter', $null, '', 'B1:D3'),
	@('across-wide', $null, '', 'A1:E3'), @('filtered-table-beside', $filtered, 'G4:H8', 'C5:C6'),
	@('filtered-table-selected', $filtered, 'G4:H8', 'G5'), @('filtered-table-below', $filtered, 'G10:H13', 'C5'),
	@('filtered-table-under', $filtered, 'B10:D13', 'C9')
)
$own = Start-OwnExcel
$excel = $own.App
$out = @()
try {
	foreach ($case in $cases) {
		$wb = $excel.Workbooks.Add(-4167)
		$ws = $wb.Worksheets.Item(1)
		foreach ($column in $columns) { for ($row = 1; $row -le 15; $row++) { $ws.Range("$column$row").Value2 = [double]$row } }
		for ($row = 3; $row -le 7; $row++) { $ws.Range("B$row").Formula = [string]$(if ($row -in 4, 6) { 'Hide' } else { 'Keep' }) }
		[void]$ws.Range('A8:E8').ClearContents()
		$setup = $null
		try {
			if ($case.Count -gt 4) { [void]$ws.ListObjects.Add(1, $ws.Range('B2:D7'), $null, 1); [void]$ws.ListObjects.Item(1).Range.AutoFilter(1, '=Keep') }
			elseif ($case[1] -and $case[1] -ne $guard -and $case[1] -ne $hide -and $case[1] -ne $collapse) { & $case[1] $ws $case[2] }
			if ($case.Count -le 4) { [void]$ws.Range('B2:D7').AutoFilter(1, '=Keep') }
			if ($case[1] -eq $guard -or $case[1] -eq $hide -or $case[1] -eq $collapse) { & $case[1] $ws $case[2] }
		} catch { $setup = $_.Exception.Message }
		$was = @(1..15 | Where-Object { $ws.Rows.Item($_).Hidden })
		$failed = $null
		try { [void]$ws.Range($case[3]).Delete(-4162) } catch { $failed = $_.Exception.Message }
		$entry = [ordered]@{ name = $case[0]; at = $case[2]; band = $case[3]; was = $was; error = $failed }
		if ($setup) { $entry.setup = $setup }
		$entry.rows = [ordered]@{}
		foreach ($column in 'C', 'AA') { $entry.rows[$column] = @(1..15 | ForEach-Object { $v = $ws.Range("$column$_").Value2; if ($v -is [double]) { [int]$v } else { 0 } }) }
		$entry.hidden = @(1..15 | Where-Object { $ws.Rows.Item($_).Hidden })
		$entry.tables = @(for ($i = 1; $i -le $ws.ListObjects.Count; $i++) { $ws.ListObjects.Item($i).Range.Address($false, $false) })
		$entry.pivots = @(for ($i = 1; $i -le $ws.PivotTables().Count; $i++) { $ws.PivotTables($i).TableRange1.Address($false, $false) })
		if ($ws.AutoFilter) { $entry.filter = $ws.AutoFilter.Range.Address($false, $false) }
		if ($case[1] -eq $merge) { $entry.merges = @(foreach ($cell in $ws.Range('A1:H15').Cells) { if ($cell.MergeCells -and $cell.MergeArea.Cells.Item(1).Address() -eq $cell.Address()) { $cell.MergeArea.Address($false, $false) } }) }
		if ($case[1] -eq $array) { $entry.arrays = @(foreach ($cell in $ws.Range('G1:G15').Cells) { if ($cell.HasArray -and $cell.CurrentArray.Cells.Item(1).Address() -eq $cell.Address()) { $cell.CurrentArray.Address($false, $false) } }) }
		$out += $entry
		$wb.Close($false)
		[void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb)
	}
	$lines = $out | ForEach-Object { "`t`t" + ($_ | ConvertTo-Json -Depth 5 -Compress) }
	"{`n`t`"excel`": `"$($excel.Version) build $($excel.Build)`",`n`t`"cases`": [`n$($lines -join ",`n")`n`t]`n}" | Set-Content (Join-Path $OutDir 'excel-filter-shift-up-objects.json')
} finally {
	$ws = $null; $wb = $null; $excel = $null
	Stop-OwnExcel $own
}
