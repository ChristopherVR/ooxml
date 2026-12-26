# Requires desktop Excel. Generates PivotTables with what the other generators leave out: formats of
# items, values and buttons, conditional formats, texts for errors and empty cells, a date field in
# the report filter, a timeline beside a Date Filter and over two reports, a calculated field over
# a number group, and calculated items on two fields and beside groups and filters. (A formula for
# one cell of a calculated item cannot be entered through COM.) Everything goes through the documented COM object model.
# native-pivot-options-evidence.json holds the cells Excel computed.
# Usage: pwsh -File generate-excel-pivot-options.ps1 [-Only name,name] [-OutDir dir]
param([string[]]$Only = @(), [string]$OutDir = $PSScriptRoot)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '../../scripts/xlsx/excel-own-instance.ps1')
$both = @('Region', 'Both', '=East+West')
$mix = @('Category', 'Mix', '=Fruit*Veg')
$gap = @('Region', 'Gap', '=West-East')
$sum = @('Category', 'Produce', '=Fruit+Veg')
# items: calculated items (field, name, formula) in solve order. hide: items to hide. page: the report filter field and
# its item. group: field, start, end, by. months: a date field to group by months and years. label/value: a PivotFilters type with its value. after: a script.
$cases = @(
	@{ name = 'items-both'; items = @(, $both) },
	@{ name = 'items-both-mix-gap'; items = @($both, $mix, $gap) },
	@{ name = 'items-both-gap-mix'; items = @($both, $gap, $mix) },
	@{ name = 'items-both-mix-twice'; items = @($both, $mix, @('Region', 'Twice', '=Both*2')) },
	@{ name = 'items-mix-hidden'; items = @($both, $mix); hide = @(@('Region', 'Both'), @('Category', 'Fruit')) },
	@{ name = 'items-ratio-crossed'; items = @(@('Region', 'Share', '=East/West'), $sum) },
	@{ name = 'items-crossed-ratio'; items = @($sum, @('Region', 'Share', '=East/West')) },
	@{ name = 'items-page'; items = @(, $both); page = @('Store', 'North') },
	@{ name = 'items-page-all'; items = @($both, $mix); page = @('Store') },
	@{ name = 'items-label-filter'; items = @(, $both); label = @('Category', 16, 'Veg') },
	@{ name = 'items-value-filter'; items = @(, $both); value = @('Category', 10, 60) },
	@{ name = 'items-top-filter'; items = @(, $both); value = @('Category', 1, 1) },
	@{ name = 'items-field'; items = @(, $both); calc = @('Net', '=Amount-Quantity') },
	@{ name = 'items-field-crossed'; items = @($both, $mix); calc = @('Ratio', '=Amount/Quantity') },
	@{ name = 'items-rows3'; items = @(, $both); rows = @('Category', 'Store') },
	@{ name = 'items-rows3-page'; items = @(, $both); rows = @('Category', 'Quarter'); page = @('Store', 'North') },
	@{ name = 'items-inner'; items = @(, $both); rows = @('Category', 'Store', 'Region'); cols = '' },
	@{ name = 'items-outer'; items = @(, $both); rows = @('Region', 'Category', 'Store'); cols = '' },
	@{ name = 'items-cols3'; items = @(, $both); rows = @('Category'); cols = @('Region', 'Store') },
	@{ name = 'items-crossed-rows3'; items = @($both, $mix); rows = @('Category', 'Store') },
	@{ name = 'items-inner-hidden'; items = @(, $both); rows = @('Category', 'Store'); hide = @(, @('Store', 'North')) },
	@{ name = 'items-hidden-other'; items = @(, $both); hide = @(, @('Category', 'Fruit')) },
	@{ name = 'items-date-page'; items = @(, $both); rows = @('Day'); page = @('Store', 'North') },
	@{ name = 'items-date-between'; items = @(, $both); rows = @('Day'); page = @('Store', 'North'); between = @('Day', '2023-11-01', '2024-01-10') },
	@{ name = 'items-timeline'; items = @(, $both); timeline = @('Paid', '2024-02-01', '2024-02-10') },
	@{ name = 'items-timeline-axis'; items = @(, $both); rows = @('Paid'); page = @('Store', 'North'); timeline = @('Paid', '2024-02-01', '2024-02-29') },
	@{ name = 'items-row-only'; items = @(, $mix); cols = ''; page = @('Store', 'North') },
	@{ name = 'items-value-filter-low'; items = @(, $both); value = @('Category', 11, 60) },
	@{ name = 'items-inner-top'; items = @(, $both); rows = @('Category', 'Store'); value = @('Store', 1, 1) },
	@{ name = 'calc-over-group-sum'; rows = @('Score'); cols = ''; group = @('Score', 0, 39, 10); calc = @('Both', '=Score+Quantity') },
	@{ name = 'calc-over-group-shown'; rows = @('Score'); cols = ''; group = @('Score', 0, 39, 10); calc = @('Double', '=Score*2'); after = {
			param($pivot) $pivot.AddDataField($pivot.PivotFields('Score'), 'Sum of Score', -4157) } },
	@{ name = 'calc-over-group-later'; rows = @('Score'); cols = ''; group = @('Score', 0, 39, 10); after = {
			param($pivot) $pivot.CalculatedFields().Add('Double', '=Score*2', $true); $pivot.AddDataField($pivot.PivotFields('Double'), 'Sum of Double', -4157) } },
	@{ name = 'calc-over-group-off'; rows = @('Score'); cols = ''; group = @('Score', 0, 39, 10); calc = @('Double', '=Score*2'); after = {
			param($pivot) $pivot.PivotFields('Score').Orientation = 0; $pivot.PivotFields('Category').Orientation = 1 } },
	@{ name = 'calc-over-dates'; rows = @('Day'); cols = ''; months = 'Day'; calc = @('Later', '=Day+Quantity') },
	@{ name = 'calc-over-group'; rows = @('Score'); cols = ''; group = @('Score', 0, 39, 10); calc = @('Double', '=Score*2') },
	@{ name = 'page-date'; page = @('Day'); cols = '' },
	@{ name = 'texts'; calc = @('Ratio', '=Amount/Returns'); after = {
			param($pivot) $pivot.DisplayErrorString = $true; $pivot.ErrorString = 'bad'; $pivot.NullString = 'n/a' } },
	@{ name = 'texts-zero'; after = { param($pivot) $pivot.DisplayNullString = $false } },
	@{ name = 'formats'; calc = @('Net', '=Amount-Quantity'); cols = ''; after = {
			param($pivot)
			$pivot.PivotFields('Category').PivotItems('Veg').LabelRange.Font.Bold = $true
			$pivot.PivotFields('Category').PivotItems('Veg').DataRange.Interior.Color = 65535
			$pivot.DataBodyRange.Columns.Item(1).Font.Italic = $true
			$pivot.TableRange1.Rows.Item($pivot.TableRange1.Rows.Count).Font.Color = 255 } },
	@{ name = 'formats-columns'; after = {
			param($pivot)
			$pivot.PivotFields('Region').PivotItems('West').DataRange.Font.Bold = $true
			$pivot.PivotFields('Region').PivotItems('East').LabelRange.Interior.Color = 65535
			$pivot.PivotFields('Category').LabelRange.Font.Italic = $true } },
	@{ name = 'conditions'; after = {
			param($pivot)
			$one = $pivot.DataBodyRange.Cells.Item(1, 1)
			$rule = $one.FormatConditions.Add(1, 5, '=14'); $rule.Interior.Color = 65535; $rule.ScopeType = 1
			$bars = $pivot.DataBodyRange.Cells.Item(1, 2).FormatConditions.AddColorScale(2); $bars.ScopeType = 2 } },
	@{ name = 'timeline-date-filter'; rows = @('Day'); cols = ''; timeline = @('Paid', '2024-02-01', '2024-03-31'); between = @('Day', '2023-11-01', '2024-01-31') },
	@{ name = 'timeline-two'; cols = ''; timeline = @('Paid', '2024-02-01', '2024-02-29'); second = $true }
)
if ($Only.Count) { $Only = @($Only | ForEach-Object { $_.Split(',') }); $cases = @($cases | Where-Object { $Only -contains $_.name }) }
$rows = @(
	@('Category', 'Region', 'Store', 'Amount', 'Quantity', 'Score', 'Returns', 'Day', 'Paid', 'Quarter'),
	@('Fruit', 'East', 'North', 10, 2, 5, 1, 45245, 45323, 1), @('Fruit', 'West', 'South', 20, 3, 15, 0, 45250, 45350, 2),
	@('Veg', 'East', 'North', 5, 4, 25, 2, 45280, 45355, 1), @('Veg', 'West', 'North', 15, 5, 35, 0, 45300, 45340, 2),
	@('Fruit', 'East', 'South', 7, 6, 12, 2, 45310, 45380, 1), @('Nuts', 'West', 'South', 30, 1, 8, 1, 45320, 45330, 2)
)
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Get-Cells($pivot) {
	$lines = @()
	foreach ($row in $pivot.TableRange1.Rows) {
		$line = @(); foreach ($cell in $row.Cells) { $line += if ($cell.Value2 -is [int]) { [string]$cell.Text } else { $cell.Value2 } }
		$lines += , $line
	}
	return , $lines
}
function Clear-Author($file) {
	$zip = [IO.Compression.ZipFile]::Open($file, 'Update')
	try {
		foreach ($part in @($zip.Entries.FullName | Where-Object { $_ -match '^(docProps/core|xl/workbook|xl/pivotCache/pivotCacheDefinition\d+)\.xml$' })) {
			$entry = $zip.GetEntry($part)
			$reader = [IO.StreamReader]::new($entry.Open()); $text = $reader.ReadToEnd(); $reader.Dispose()
			$text = $text -replace '<cp:lastModifiedBy>[^<]*<', '<cp:lastModifiedBy>Fixture Author<' -replace '<dc:creator>[^<]*<', '<dc:creator>Fixture Author<'
			$text = $text -replace '<mc:AlternateContent[^>]*><mc:Choice Requires="x15"><x15ac:absPath[^>]*/></mc:Choice></mc:AlternateContent>', '' -replace 'refreshedBy="[^"]*"', 'refreshedBy="Fixture Author"'
			$entry.Delete()
			$writer = [IO.StreamWriter]::new($zip.CreateEntry($part).Open(), [Text.UTF8Encoding]::new($false)); $writer.Write($text); $writer.Dispose()
		}
	} finally { $zip.Dispose() }
}
function New-Report($cache, $case, $target, $name) {
	$pivot = $cache.CreatePivotTable($target, $name)
	foreach ($field in ($case.rows ?? @('Category'))) { $pivot.PivotFields($field).Orientation = 1 }
	$cols = $case.cols ?? 'Region'
	foreach ($field in @($cols | Where-Object { $_ })) { $pivot.PivotFields($field).Orientation = 2 }
	if ($case.page) { $pivot.PivotFields($case.page[0]).Orientation = 3 }
	$pivot.RowAxisLayout(1)
	[void]$pivot.AddDataField($pivot.PivotFields('Amount'), 'Sum of Amount', -4157)
	return $pivot
}
$evidence = [ordered]@{}
$own = Start-OwnExcel
try {
	$excel = $own.App
	foreach ($case in $cases) {
		$wb = $excel.Workbooks.Add()
		$data = $wb.Worksheets.Item(1)
		$data.Name = 'Data'
		for ($r = 0; $r -lt $rows.Count; $r++) {
			for ($c = 0; $c -lt $rows[0].Count; $c++) { $data.Cells.Item($r + 1, $c + 1).Formula = [string]$rows[$r][$c] }
		}
		$data.Range('H2:I7').NumberFormat = 'yyyy-mm-dd'
		$summary = $wb.Worksheets.Add()
		$summary.Name = 'Summary'
		$cache = $wb.PivotCaches().Create(1, 'Data!R1C1:R7C10', 6)
		$pivot = New-Report $cache $case $summary.Range('A4') 'OptionPivot'
		try {
			if ($case.calc) {
				[void]$pivot.CalculatedFields().Add($case.calc[0], $case.calc[1], $true)
				[void]$pivot.AddDataField($pivot.PivotFields($case.calc[0]), "Sum of $($case.calc[0])", -4157)
			}
			foreach ($item in @($case.items | Where-Object { $_ })) { [void]$pivot.PivotFields($item[0]).CalculatedItems().Add($item[1], $item[2], $true) }
			# Excel refuses to group a field of a report with calculated items, and the other way round.
			if ($case.group) {
				$field = $pivot.PivotFields($case.group[0])
				[void]$field.DataRange.Cells.Item(1, 1).Group([double]$case.group[1], [double]$case.group[2], [double]$case.group[3])
			}
			if ($case.months) {
				[void]$pivot.PivotFields($case.months).DataRange.Cells.Item(1, 1).Group($true, $true, [Reflection.Missing]::Value, [object[]]@($false, $false, $false, $false, $true, $false, $true))
			}
			foreach ($item in @($case.hide | Where-Object { $_ })) { $pivot.PivotFields($item[0]).PivotItems($item[1]).Visible = $false }
			if ($case.page.Count -gt 1) {
				$field = $pivot.PivotFields($case.page[0])
				$wanted = $case.page[1]
				if ($wanted -is [int]) {
					$wanted = foreach ($item in $field.PivotItems()) { if ("$($item.Name)" -and ([datetime]$item.Name).ToOADate() -eq $case.page[1]) { $item.Name } }
				}
				$field.CurrentPage = [string]$wanted
			}
			if ($case.label) { [void]$pivot.PivotFields($case.label[0]).PivotFilters.Add2($case.label[1], [Reflection.Missing]::Value, $case.label[2]) }
			if ($case.value) { [void]$pivot.PivotFields($case.value[0]).PivotFilters.Add2($case.value[1], $pivot.PivotFields('Sum of Amount'), $case.value[2]) }
			if ($case.between) { [void]$pivot.PivotFields($case.between[0]).PivotFilters.Add2(33, [Reflection.Missing]::Value, $case.between[1], $case.between[2]) }
			if ($case.timeline) {
				$timeline = $wb.SlicerCaches.Add2($pivot, $case.timeline[0], [Reflection.Missing]::Value, 2)
				[void]$timeline.Slicers.Add($summary, [Reflection.Missing]::Value, $case.timeline[0], $case.timeline[0], 10, 300, 260, 110)
				if ($case.second) {
					$second = New-Report $cache $case $summary.Range('A20') 'SecondPivot'
					[void]$timeline.PivotTables.AddPivotTable($second)
				}
				[void]$timeline.TimelineState.SetFilterDateRange($case.timeline[1], $case.timeline[2])
			}
			if ($case.after) { & $case.after $pivot | Out-Null }
			$evidence[$case.name] = Get-Cells $pivot
			if ($second) { $evidence[$case.name + '-second'] = Get-Cells $second; $second = $null }
			$out = Join-Path $OutDir "excel-pivot-$($case.name).xlsx"
			if (Test-Path $out) { Remove-Item $out }
			$wb.SaveAs($out, 51)
			$wb.Close($false)
			Clear-Author $out
			Write-Host "$($case.name) saved"
		} catch {
			Write-Host "$($case.name) NOT MADE: $($_.InvocationInfo.ScriptLineNumber) $($_.Exception.InnerException.Message ?? $_.Exception.Message)"
			$wb.Close($false)
		}
	}
} finally { Stop-OwnExcel $own }
$json = Join-Path $OutDir 'native-pivot-options-evidence.json'
if ($Only.Count -and (Test-Path $json)) {
	$all = Get-Content -Raw $json | ConvertFrom-Json -AsHashtable
	foreach ($key in $evidence.Keys) { $all[$key] = $evidence[$key] }
	$evidence = $all
}
[IO.File]::WriteAllText($json, ($evidence | ConvertTo-Json -Depth 6) + "`n")
