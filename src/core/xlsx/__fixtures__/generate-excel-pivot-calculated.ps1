# Requires desktop Excel. Generates PivotTables with calculated fields (PivotTable.CalculatedFields,
# documented COM object model), calculated items (PivotField.CalculatedItems) and several
# PivotTables sharing one cache.
# Usage: pwsh -File generate-excel-pivot-calculated.ps1 [-Dump] [-Only name,name] [-OutDir dir]
param([switch]$Dump, [string[]]$Only = @(), [string]$OutDir = $PSScriptRoot)
$ErrorActionPreference = 'Stop'
# calc: calculated fields (name, formula) added as data fields after Sum of Amount. cols: a column
# field. calcItem: a calculated item on Region (name, formula). items: calculated items (field, name,
# formula). rows: the row fields (Category by default). hide: an item to hide (field, item). drop: a
# field taken off the axes after its items are added. shared: a second PivotTable on the cache.
$cases = @(
	@{ name = 'calc-ratio'; calc = @(@('Ratio', '=Amount/Quantity'), @('Bonus', '=IF(Amount>20,Amount*0.1,0)')) },
	@{ name = 'calc-spaces'; calc = ,@('Line Total', "='Unit Price'*Quantity") },
	@{ name = 'calc-div0'; calc = ,@('Per Unit', '=Amount/Returns') },
	@{ name = 'calc-columns'; calc = ,@('Margin', '=Amount-Quantity*2'); cols = 'Region' },
	@{ name = 'calc-hidden'; calc = @(@('Tax', '=Amount*0.2'), @('Net', '=Amount-Tax')); hideFirst = $true },
	@{ name = 'calc-item'; calcItem = @('Both', "=East+West"); cols = 'Region' },
	@{ name = 'calc-item-rows'; rows = @('Region'); cols = 'Category'; items = @(,@('Region', 'Twice', '=West*2')) },
	@{ name = 'calc-item-category'; cols = 'Region'; items = @(,@('Category', 'Produce', "='Category'[Fruit]+Veg")) },
	@{ name = 'calc-item-subtotal'; rows = @('Category', 'Region'); items = @(,@('Region', 'Both', '=East+West')) },
	@{ name = 'calc-item-hidden'; cols = 'Region'; items = @(,@('Region', 'Both', '=East+West')); hide = @('Region', 'East') },
	@{ name = 'calc-item-chain'; cols = 'Region'; items = @(@('Region', 'East West', '=East+West'), @('Region', 'Double', "='East West'*2")) },
	@{ name = 'calc-item-product'; cols = 'Region'; items = @(,@('Region', 'Product', '=East*West')) },
	@{ name = 'calc-item-ratio'; cols = 'Region'; items = @(,@('Region', 'Ratio', '=West/East')) },
	@{ name = 'calc-item-off-axis'; cols = 'Region'; items = @(,@('Region', 'Both', '=East+West')); drop = 'Region' },
	@{ name = 'shared-cache'; shared = $true },
	@{ name = 'shared-cache-sheets'; shared = $true; otherSheet = $true }
)
if ($Only.Count) { $Only = @($Only | ForEach-Object { $_.Split(',') }); $cases = @($cases | Where-Object { $Only -contains $_.name }) }
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Dump($label, $pivot) {
	Write-Host "== $label $($pivot.TableRange2.Address())"
	foreach ($row in $pivot.TableRange2.Rows) {
		$line = @(); foreach ($cell in $row.Cells) { $line += [string]$cell.Value2 }
		Write-Host ($line -join ' | ')
	}
}
try {
	foreach ($case in $cases) {
		$out = Join-Path $OutDir ('excel-pivot-' + $case.name + '.xlsx')
		$wb = $excel.Workbooks.Add()
		$data = $wb.Worksheets.Item(1)
		$data.Name = 'Data'
		$rows = @(
			@('Category', 'Region', 'Amount', 'Quantity', 'Unit Price', 'Returns'),
			@('Fruit', 'East', 10, 2, 1.5, 1), @('Fruit', 'West', 20, 3, 2, 0), @('Veg', 'East', 5, 4, 0.5, 0),
			@('Veg', 'West', 15, 5, 1.25, 0), @('Fruit', 'East', 7, 6, 3, 2), @('Nuts', 'West', 30, 1, 4, 1)
		)
		for ($r = 0; $r -lt $rows.Count; $r++) {
			for ($c = 0; $c -lt $rows[0].Count; $c++) {
				$v = $rows[$r][$c]
				if ($v -is [string]) { $data.Cells.Item($r + 1, $c + 1).Value2 = [string]$v }
				else { $data.Cells.Item($r + 1, $c + 1).Value2 = [double]$v }
			}
		}
		$summary = $wb.Worksheets.Add()
		$summary.Name = 'Summary'
		$cache = $wb.PivotCaches().Create(1, 'Data!R1C1:R7C6', 6)
		$pivot = $cache.CreatePivotTable($summary.Range('A3'), 'CalcPivot')
		$rowFields = @('Category'); if ($case.rows) { $rowFields = $case.rows }
		foreach ($field in $rowFields) { $pivot.PivotFields($field).Orientation = 1 }
		if ($case.cols) { $pivot.PivotFields($case.cols).Orientation = 2 }
		$pivot.RowAxisLayout(1)
		[void]$pivot.AddDataField($pivot.PivotFields('Amount'), 'Sum of Amount', -4157)
		foreach ($entry in @($case.calc | Where-Object { $_ })) {
			[void]$pivot.CalculatedFields().Add($entry[0], $entry[1], $true)
		}
		$first = $true
		foreach ($entry in @($case.calc | Where-Object { $_ })) {
			if ($case.hideFirst -and $first) { $first = $false; continue }
			$first = $false
			[void]$pivot.AddDataField($pivot.PivotFields($entry[0]), ('Sum of ' + $entry[0]), -4157)
		}
		if ($case.calcItem) { [void]$pivot.PivotFields('Region').CalculatedItems().Add($case.calcItem[0], $case.calcItem[1], $true) }
		foreach ($item in @($case.items | Where-Object { $_ })) { [void]$pivot.PivotFields($item[0]).CalculatedItems().Add($item[1], $item[2], $true) }
		if ($case.drop) { $pivot.PivotFields($case.drop).Orientation = 0 }
		if ($case.hide) { $pivot.PivotFields($case.hide[0]).PivotItems($case.hide[1]).Visible = $false }
		if ($Dump) { Dump $case.name $pivot }
		if ($case.shared) {
			$target = $summary
			$at = 'E3'
			if ($case.otherSheet) { $target = $wb.Worksheets.Add(); $target.Name = 'Second'; $at = 'A3' }
			$second = $cache.CreatePivotTable($target.Range($at), 'RegionPivot')
			$second.PivotFields('Region').Orientation = 1
			$second.RowAxisLayout(1)
			[void]$second.AddDataField($second.PivotFields('Quantity'), 'Sum of Quantity', -4157)
			if ($Dump) { Dump 'second' $second }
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
