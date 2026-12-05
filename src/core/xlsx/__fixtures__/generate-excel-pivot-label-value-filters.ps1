# Requires desktop Excel. Generates PivotTables with label (caption), value and Top 10 filters
# (PivotField.PivotFilters.Add2, documented COM object model) on the outer or inner row field.
# Usage: pwsh -File generate-excel-pivot-label-value-filters.ps1 [-Dump] [-Only name,name] [-OutDir dir]
param([switch]$Dump, [string[]]$Only = @(), [string]$OutDir = $PSScriptRoot)
$ErrorActionPreference = 'Stop'
# type: XlPivotFilterType. field: the filtered row field. v1/v2: Value1/Value2. measure: the data
# field a value filter evaluates. inner: a second row field (Region) under Category. cols: a
# column field. field2/type2/v1b: a second filter on another row field.
$cases = @(
	@{ name = 'caption-not-equal'; type = 16; v1 = 'Banana' },
	@{ name = 'caption-begins'; type = 17; v1 = 'b' },
	@{ name = 'caption-not-begins'; type = 18; v1 = 'B' },
	@{ name = 'caption-ends'; type = 19; v1 = 'y' },
	@{ name = 'caption-not-ends'; type = 20; v1 = 'Y' },
	@{ name = 'caption-contains'; type = 21; v1 = 'an' },
	@{ name = 'caption-not-contains'; type = 22; v1 = 'an' },
	@{ name = 'caption-greater'; type = 23; v1 = 'cherry' },
	@{ name = 'caption-greater-equal'; type = 24; v1 = 'Cherry' },
	@{ name = 'caption-less'; type = 25; v1 = 'Cherry' },
	@{ name = 'caption-less-equal'; type = 26; v1 = 'cherry' },
	@{ name = 'caption-between'; type = 27; v1 = 'B'; v2 = 'D' },
	@{ name = 'caption-not-between'; type = 28; v1 = 'B'; v2 = 'D' },
	@{ name = 'caption-wildcard'; type = 17; v1 = 'b?n' },
	@{ name = 'value-equal'; type = 7; v1 = 30 },
	@{ name = 'value-not-equal'; type = 8; v1 = 30 },
	@{ name = 'value-greater-equal'; type = 10; v1 = 30 },
	@{ name = 'value-less-equal'; type = 12; v1 = 25 },
	@{ name = 'value-between'; type = 13; v1 = 20; v2 = 40 },
	@{ name = 'value-not-between'; type = 14; v1 = 20; v2 = 40 },
	@{ name = 'value-second-measure'; type = 9; v1 = 1; measure = 'Count of Amount' },
	@{ name = 'columns-value-greater'; type = 9; v1 = 25; cols = 'Region' },
	@{ name = 'top-count'; type = 1; v1 = 3 },
	@{ name = 'top-count-tie'; type = 1; v1 = 2 },
	@{ name = 'bottom-count'; type = 2; v1 = 2 },
	@{ name = 'top-percent'; type = 3; v1 = 50 },
	@{ name = 'bottom-percent'; type = 4; v1 = 30 },
	@{ name = 'top-sum'; type = 5; v1 = 80 },
	@{ name = 'bottom-sum'; type = 6; v1 = 40 },
	@{ name = 'inner-top-count'; type = 1; v1 = 1; inner = $true; field = 'Region' },
	@{ name = 'inner-value-greater'; type = 9; v1 = 15; inner = $true; field = 'Region' },
	@{ name = 'inner-caption-equal'; type = 15; v1 = 'East'; inner = $true; field = 'Region' },
	@{ name = 'outer-top-inner'; type = 1; v1 = 2; inner = $true },
	@{ name = 'two-fields'; type = 21; v1 = 'e'; inner = $true; field2 = 'Region'; type2 = 1; v1b = 1 }
)
if ($Only.Count) { $Only = @($Only | ForEach-Object { $_.Split(',') }); $cases = @($cases | Where-Object { $Only -contains $_.name }) }
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$missing = [Type]::Missing
Add-Type -AssemblyName System.IO.Compression.FileSystem
try {
	foreach ($case in $cases) {
		$out = Join-Path $OutDir ('excel-pivot-filter-' + $case.name + '.xlsx')
		$wb = $excel.Workbooks.Add()
		$data = $wb.Worksheets.Item(1)
		$data.Name = 'Data'
		$rows = @(
			@('Category', 'Region', 'Amount'),
			@('Apple', 'East', 10), @('Banana', 'West', 20), @('Cherry', 'East', 5),
			@('Date', 'West', 15), @('Apple', 'West', 7), @('Elderberry', 'East', 30),
			@('Fig', 'West', 12), @('Banana', 'East', 18), @('Cherry', 'West', 25),
			@('Grape', 'East', 3)
		)
		for ($r = 0; $r -lt $rows.Count; $r++) {
			for ($c = 0; $c -lt 3; $c++) {
				$v = $rows[$r][$c]
				if ($v -is [int]) { $data.Cells.Item($r + 1, $c + 1).Value2 = [double]$v }
				else { $data.Cells.Item($r + 1, $c + 1).Value2 = [string]$v }
			}
		}
		$summary = $wb.Worksheets.Add()
		$summary.Name = 'Summary'
		$cache = $wb.PivotCaches().Create(1, 'Data!R1C1:R11C3', 6)
		$pivot = $cache.CreatePivotTable($summary.Range('A3'), 'FilterPivot')
		$pivot.PivotFields('Category').Orientation = 1
		if ($case.inner) { $pivot.PivotFields('Region').Orientation = 1 }
		if ($case.cols) { $pivot.PivotFields($case.cols).Orientation = 2 }
		$pivot.RowAxisLayout(1)
		$sum = $pivot.AddDataField($pivot.PivotFields('Amount'), 'Sum of Amount', -4157)
		$measure = $sum
		if ($case.measure) { $measure = $pivot.AddDataField($pivot.PivotFields('Amount'), $case.measure, -4112) }
		$field = if ($case.field) { $case.field } else { 'Category' }
		$v2 = if ($null -ne $case.v2) { $case.v2 } else { $missing }
		$dataField = if ($case.type -le 14) { $measure } else { $missing }
		[void]$pivot.PivotFields($field).PivotFilters.Add2($case.type, $dataField, $case.v1, $v2)
		if ($case.field2) { [void]$pivot.PivotFields($case.field2).PivotFilters.Add2($case.type2, $sum, $case.v1b, $missing) }
		if ($Dump) {
			Write-Host "== $($case.name) $($pivot.TableRange2.Address())"
			foreach ($row in $pivot.TableRange2.Rows) {
				$line = @(); foreach ($cell in $row.Cells) { $line += [string]$cell.Value2 }
				Write-Host ($line -join ' | ')
			}
		}
		$wb.SaveAs($out, 51)
		$wb.Close($false)
		$zip = [IO.Compression.ZipFile]::Open($out, 'Update')
		try {
			foreach ($part in @('docProps/core.xml', 'xl/workbook.xml', 'xl/pivotCache/pivotCacheDefinition1.xml')) {
				$entry = $zip.GetEntry($part)
				if (-not $entry) { continue }
				$reader = [IO.StreamReader]::new($entry.Open()); $text = $reader.ReadToEnd(); $reader.Dispose()
				$text = [regex]::Replace($text, '<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', '<cp:lastModifiedBy>Fixture Author</cp:lastModifiedBy>')
				$text = [regex]::Replace($text, '<dc:creator>[^<]*</dc:creator>', '<dc:creator>Fixture Author</dc:creator>')
				$text = [regex]::Replace($text, '<mc:AlternateContent[^>]*><mc:Choice Requires="x15"><x15ac:absPath[^>]*/></mc:Choice></mc:AlternateContent>', '')
				$text = [regex]::Replace($text, 'refreshedBy="[^"]*"', 'refreshedBy="Fixture Author"')
				$entry.Delete()
				$writer = [IO.StreamWriter]::new($zip.CreateEntry($part).Open(), [Text.UTF8Encoding]::new($false)); $writer.Write($text); $writer.Dispose()
			}
		} finally { $zip.Dispose() }
		Write-Host $out
	}
} finally {
	$excel.Quit()
	[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}
