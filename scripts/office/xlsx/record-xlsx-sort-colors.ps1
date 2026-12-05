<#
Records Excel 16's Data > Sort on cell colour, font colour and conditional-format icon (On Top and
On Bottom, one and several levels, direct, theme and conditional-format colours). Each case is a
copy of one data sheet, sorted through the documented Sort object; the workbook keeps each
sheet's sortState and Excel's resulting row order, and the JSON lists the IDs (column A) in that
order. Documented COM only.

Usage: pwsh scripts/office/xlsx/record-xlsx-sort-colors.ps1 -Out <folder>
Writes <folder>/excel-sort-colors.xlsx and <folder>/excel-sort-colors.json.
#>
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$Out = (Resolve-Path $Out).Path
$rgb = { param($r, $g, $b) $r + 256 * $g + 65536 * $b }
$RED = & $rgb 255 0 0; $YELLOW = & $rgb 255 255 0; $BLUE = & $rgb 0 0 255; $GREEN = & $rgb 0 176 80
$CF_FILL = & $rgb 255 199 206; $CF_FONT = & $rgb 156 0 6
$values = 10, 80, 35, 60, 5, 95, 50, 20, 70, 45, 30, 88
$fills = 'red', '', 'yellow', 'red', 'theme', '', 'yellow', 'red', '', 'theme', 'yellow', ''
$fonts = 'blue', '', 'green', 'blue', '', 'green', 'blue', '', '', 'green', 'blue', ''
$n = $values.Count
$x = New-Object -ComObject Excel.Application
$x.Visible = $false; $x.DisplayAlerts = $false
try {
	$wb = $x.Workbooks.Add()
	$data = $wb.Worksheets.Item(1)
	$data.Name = 'Data'
	$data.Range('A1:D1').Value2 = [object[]]@('ID', 'Value', 'Label', 'Score')
	for ($i = 0; $i -lt $n; $i++) {
		$r = $i + 2
		$data.Cells.Item($r, 1).Value2 = $i + 1
		$data.Cells.Item($r, 2).Value2 = $values[$i]
		$data.Cells.Item($r, 3).Value2 = "item $($i + 1)"
		$data.Cells.Item($r, 4).Value2 = $values[$i]
		switch ($fills[$i]) {
			'red' { $data.Cells.Item($r, 2).Interior.Color = $RED }
			'yellow' { $data.Cells.Item($r, 2).Interior.Color = $YELLOW }
			'theme' { $data.Cells.Item($r, 2).Interior.ThemeColor = 5; $data.Cells.Item($r, 2).Interior.TintAndShade = 0.4 }
		}
		switch ($fonts[$i]) {
			'blue' { $data.Cells.Item($r, 3).Font.Color = $BLUE }
			'green' { $data.Cells.Item($r, 3).Font.Color = $GREEN }
		}
	}
	$score = $data.Range("D2:D$($n + 1)")
	$null = $score.FormatConditions.AddIconSetCondition()
	$icons = $score.FormatConditions.Item(1)
	$icons.IconSet = $wb.IconSets.Item(4) # xl3Arrows
	$cf = $score.FormatConditions.Add(1, 5, '=50') # xlCellValue, xlGreater
	$cf.Interior.Color = $CF_FILL
	$cf.Font.Color = $CF_FONT

	# name, column, sortOn (1 cell colour, 2 font colour, 3 icon), order (1 On Top, 2 On Bottom), what
	$cases = @(
		@{ name = 'cell-red-top'; levels = @(@{ col = 2; on = 1; order = 1; color = $RED }) },
		@{ name = 'cell-yellow-bottom'; levels = @(@{ col = 2; on = 1; order = 2; color = $YELLOW }) },
		@{ name = 'cell-theme-top'; levels = @(@{ col = 2; on = 1; order = 1; color = [int]$data.Cells.Item(6, 2).Interior.Color }) },
		@{ name = 'font-blue-top'; levels = @(@{ col = 3; on = 2; order = 1; color = $BLUE }) },
		@{ name = 'font-green-bottom'; levels = @(@{ col = 3; on = 2; order = 2; color = $GREEN }) },
		@{ name = 'icon-up-top'; levels = @(@{ col = 4; on = 3; order = 1; icon = 3 }) },
		@{ name = 'icon-down-bottom'; levels = @(@{ col = 4; on = 3; order = 2; icon = 1 }) },
		@{ name = 'cf-fill-top'; levels = @(@{ col = 4; on = 1; order = 1; color = $CF_FILL }) },
		@{ name = 'cf-font-bottom'; levels = @(@{ col = 4; on = 2; order = 2; color = $CF_FONT }) },
		@{ name = 'multi-levels'; levels = @(
				@{ col = 2; on = 1; order = 1; color = $RED },
				@{ col = 2; on = 1; order = 1; color = $YELLOW },
				@{ col = 2; on = 0; order = 1 }) }
	)
	$results = [ordered]@{}
	foreach ($case in $cases) {
		$data.Copy([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
		$ws = $wb.Worksheets.Item($wb.Worksheets.Count)
		$ws.Name = $case.name
		$sort = $ws.Sort
		$sort.SortFields.Clear()
		foreach ($level in $case.levels) {
			$key = $ws.Range($ws.Cells.Item(2, $level.col), $ws.Cells.Item($n + 1, $level.col))
			$field = $sort.SortFields.Add($key, $level.on, $level.order)
			if ($level.color) { $field.SortOnValue.Color = $level.color }
			if ($level.icon) { $field.SetIcon($wb.IconSets.Item(4).Item($level.icon)) }
		}
		$sort.SetRange($ws.Range("A1:D$($n + 1)"))
		$sort.Header = 1
		$sort.Apply()
		$results[$case.name] = @(for ($r = 2; $r -le $n + 1; $r++) { [int]$ws.Cells.Item($r, 1).Value2 })
		"$($case.name): $($results[$case.name] -join ' ')"
	}
	$path = Join-Path $Out 'excel-sort-colors.xlsx'
	if (Test-Path $path) { Remove-Item $path }
	$wb.SaveAs($path, 51)
	$wb.Close($false)
} finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
[ordered]@{ excel = 'Excel 16 (Microsoft 365), Data > Sort through Worksheet.Sort'; orders = $results } |
	ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (Join-Path $Out 'excel-sort-colors.json')
