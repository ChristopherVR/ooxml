param([string]$OutDir = $PSScriptRoot, [string[]]$Only = @())
# Requires desktop Excel. Generates PivotTables that share one cache with slicers (Report
# Connections), a calculated field on a pivot with a number group, and a number group used as
# the report filter. Also records what Excel shows after a slicer change
# (native-pivot-connections-evidence.json) and whether Excel lets two reports overlap.
$ErrorActionPreference = 'Stop'
$missing = [Type]::Missing
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
Add-Type -AssemblyName System.IO.Compression.FileSystem
$evidence = [ordered]@{}
function Cells($pivot) {
	$lines = @()
	foreach ($row in $pivot.TableRange2.Rows) {
		$line = @(); foreach ($cell in $row.Cells) { $line += ,$cell.Value2 }
		$lines += ,$line
	}
	return ,$lines
}
function Scrub($out) {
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
}
function NewBook() {
	$wb = $excel.Workbooks.Add()
	$data = $wb.Worksheets.Item(1)
	$data.Name = 'Data'
	$rows = @(
		@('Category', 'Region', 'Amount', 'Quantity'),
		@('Fruit', 'East', 10, 2), @('Fruit', 'West', 20, 3), @('Veg', 'East', 5, 4),
		@('Veg', 'West', 15, 5), @('Fruit', 'East', 7, 6), @('Nuts', 'West', 30, 1)
	)
	for ($r = 0; $r -lt $rows.Count; $r++) {
		for ($c = 0; $c -lt 4; $c++) {
			$v = $rows[$r][$c]
			if ($v -is [string]) { $data.Cells.Item($r + 1, $c + 1).Value2 = [string]$v }
			else { $data.Cells.Item($r + 1, $c + 1).Value2 = [double]$v }
		}
	}
	$summary = $wb.Worksheets.Add()
	$summary.Name = 'Summary'
	$cache = $wb.PivotCaches().Create(1, 'Data!R1C1:R7C4', 6)
	return @($wb, $summary, $cache)
}
function TwoPivots($summary, $cache) {
	$first = $cache.CreatePivotTable($summary.Range('A3'), 'CatPivot')
	$first.PivotFields('Category').Orientation = 1
	$first.RowAxisLayout(1)
	[void]$first.AddDataField($first.PivotFields('Amount'), 'Sum of Amount', -4157)
	$second = $cache.CreatePivotTable($summary.Range('E3'), 'RegionPivot')
	$second.PivotFields('Region').Orientation = 1
	$second.RowAxisLayout(1)
	[void]$second.AddDataField($second.PivotFields('Quantity'), 'Sum of Quantity', -4157)
	return @($first, $second)
}
function Save($wb, $name) {
	$out = Join-Path $OutDir ('excel-pivot-' + $name + '.xlsx')
	$wb.SaveAs($out, 51)
	$wb.Close($false)
	Scrub $out
	Write-Host $out
}
$cases = @('slicer-both', 'slicer-one', 'calc-group', 'calc-dates', 'group-page', 'overlap')
if ($Only.Count) { $Only = @($Only | ForEach-Object { $_.Split(',') }); $cases = @($cases | Where-Object { $Only -contains $_ }) }
try {
	foreach ($case in $cases) {
		$wb, $summary, $cache = NewBook
		if ($case -eq 'slicer-both') {
			# One Category slicer connected to both reports (Report Connections), Veg cleared.
			$first, $second = TwoPivots $summary $cache
			$sc = $wb.SlicerCaches.Add2($first, 'Category')
			$sc.PivotTables.AddPivotTable($second)
			[void]$sc.Slicers.Add($summary, $missing, 'Category', 'Category', 10, 400, 140, 160)
			$sc.SlicerItems.Item('Veg').Selected = $false
			Save $wb $case
			# What Excel shows after the slicer keeps only Nuts, then after Fruit is connected alone.
			$wb2 = $excel.Workbooks.Open((Join-Path $OutDir 'excel-pivot-slicer-both.xlsx'))
			$s2 = $wb2.Worksheets.Item('Summary')
			$sc2 = $wb2.SlicerCaches.Item(1)
			$sc2.SlicerItems.Item('Fruit').Selected = $false
			$sc2.SlicerItems.Item('Veg').Selected = $false
			$sc2.SlicerItems.Item('Nuts').Selected = $true
			$evidence['slicer-both:nuts'] = [ordered]@{
				CatPivot = Cells $s2.PivotTables('CatPivot')
				RegionPivot = Cells $s2.PivotTables('RegionPivot')
			}
			$sc2.PivotTables.RemovePivotTable($s2.PivotTables('RegionPivot'))
			$evidence['slicer-both:disconnect'] = [ordered]@{
				CatPivot = Cells $s2.PivotTables('CatPivot')
				RegionPivot = Cells $s2.PivotTables('RegionPivot')
			}
			$wb2.Close($false)
		} elseif ($case -eq 'slicer-one') {
			# A Region slicer on CatPivot only; RegionPivot shares the cache but is not connected.
			$first, $second = TwoPivots $summary $cache
			$sc = $wb.SlicerCaches.Add2($first, 'Region')
			[void]$sc.Slicers.Add($summary, $missing, 'Region', 'Region', 10, 400, 140, 100)
			$sc.SlicerItems.Item('West').Selected = $false
			Save $wb $case
			$wb2 = $excel.Workbooks.Open((Join-Path $OutDir 'excel-pivot-slicer-one.xlsx'))
			$s2 = $wb2.Worksheets.Item('Summary')
			$sc2 = $wb2.SlicerCaches.Item(1)
			$sc2.PivotTables.AddPivotTable($s2.PivotTables('RegionPivot'))
			$evidence['slicer-one:connect'] = [ordered]@{
				CatPivot = Cells $s2.PivotTables('CatPivot')
				RegionPivot = Cells $s2.PivotTables('RegionPivot')
			}
			$wb2.Close($false)
		} elseif ($case -eq 'calc-group') {
			# Amount grouped 0-39 by 10 on rows, Sum of Amount and a calculated field.
			$pivot = $cache.CreatePivotTable($summary.Range('A3'), 'GroupCalc')
			$pivot.PivotFields('Amount').Orientation = 1
			$pivot.RowAxisLayout(1)
			[void]$pivot.AddDataField($pivot.PivotFields('Quantity'), 'Sum of Quantity', -4157)
			$pivot.PivotFields('Amount').DataRange.Cells(1).Group(0, 39, 10)
			$calc = $pivot.CalculatedFields().Add('Double', '=Quantity*2', $true)
			[void]$pivot.AddDataField($pivot.PivotFields('Double'), 'Sum of Double', -4157)
			$evidence['calc-group'] = Cells $pivot
			Save $wb $case
		} elseif ($case -eq 'calc-dates') {
			# A date field grouped by months and years on rows, Sum of Amount and a calculated field.
			$data = $wb.Worksheets.Item('Data')
			$data.Cells.Item(1, 2).Value2 = [string]'Date'
			$dates = @('2023-11-15', '2023-12-20', '2024-01-05', '2024-02-14', '2024-02-28', '2024-04-09')
			for ($i = 0; $i -lt 6; $i++) {
				$data.Cells.Item($i + 2, 2).Value2 = ([datetime]$dates[$i]).ToOADate()
				$data.Cells.Item($i + 2, 2).NumberFormat = 'm/d/yyyy'
			}
			$cache = $wb.PivotCaches().Create(1, 'Data!R1C1:R7C4', 6)
			$pivot = $cache.CreatePivotTable($summary.Range('A3'), 'DateCalc')
			$pivot.PivotFields('Date').Orientation = 1
			[void]$pivot.AddDataField($pivot.PivotFields('Amount'), 'Sum of Amount', -4157)
			[void]$pivot.PivotFields('Date').DataRange.Cells(1).Group($true, $true, $missing, @($false, $false, $false, $false, $true, $false, $true))
			$pivot.RowAxisLayout(1)
			[void]$pivot.CalculatedFields().Add('Double', '=Quantity*2', $true)
			[void]$pivot.AddDataField($pivot.PivotFields('Double'), 'Sum of Double', -4157)
			$evidence['calc-dates'] = Cells $pivot
			Save $wb $case
		} elseif ($case -eq 'group-page') {
			# Amount grouped by 10 as the report filter, showing 10-19.
			$pivot = $cache.CreatePivotTable($summary.Range('A3'), 'GroupPage')
			$pivot.PivotFields('Category').Orientation = 1
			$pivot.RowAxisLayout(1)
			[void]$pivot.AddDataField($pivot.PivotFields('Quantity'), 'Sum of Quantity', -4157)
			$pivot.PivotFields('Amount').Orientation = 1
			$pivot.PivotFields('Amount').DataRange.Cells(1).Group(0, 39, 10)
			$pivot.PivotFields('Amount').Orientation = 3
			$pivot.PivotFields('Amount').CurrentPage = '10-19'
			$evidence['group-page'] = Cells $pivot
			$pivot.PivotFields('Amount').CurrentPage = '0-9'
			$evidence['group-page:0-9'] = Cells $pivot
			$pivot.PivotFields('Amount').CurrentPage = '10-19'
			Save $wb $case
		} elseif ($case -eq 'overlap') {
			# Excel refuses a report over another; record what it says.
			$first = $cache.CreatePivotTable($summary.Range('A3'), 'First')
			$first.PivotFields('Category').Orientation = 1
			[void]$first.AddDataField($first.PivotFields('Amount'), 'Sum of Amount', -4157)
			try {
				$second = $cache.CreatePivotTable($summary.Range('A5'), 'Second')
				$second.PivotFields('Region').Orientation = 1
				$evidence['overlap'] = 'created'
			} catch { $evidence['overlap'] = 'refused: ' + $_.Exception.Message }
			# Growing a report into its neighbour: record both ranges before and after.
			$third = $cache.CreatePivotTable($summary.Range('D3'), 'Third')
			$third.PivotFields('Region').Orientation = 1
			$before = $first.TableRange2.Address() + ' ' + $third.TableRange2.Address()
			try { $first.PivotFields('Region').Orientation = 2; $result = 'no error' }
			catch { $result = 'refused: ' + $_.Exception.Message }
			$evidence['overlap:grow'] = $before + ' -> ' + $first.TableRange2.Address() + ' ' + $third.TableRange2.Address() + ' (' + $result + ')'
			$wb.Close($false)
		}
	}
} finally {
	$excel.Quit()
	[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}
# Only a full run records the evidence (Windows PowerShell's JSON round trip wraps arrays).
if (-not $Only.Count) {
	[IO.File]::WriteAllText((Join-Path $OutDir 'native-pivot-connections-evidence.json'), ($evidence | ConvertTo-Json -Depth 8), [Text.UTF8Encoding]::new($false))
}
