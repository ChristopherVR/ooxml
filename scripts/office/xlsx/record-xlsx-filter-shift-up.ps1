# Records Delete > Shift Cells Up on a sheet with active filter criteria: selections that run past
# the filter's last row, lie wholly below or above it, or are all hidden. The filter is six rows of
# B:D from row `top`, with "Hide" in the rows
# `hide`; `manual` rows are hidden by hand. Every cell holds its row, so `rows` names the
# rows that came to rows 1 to 15 in column AA and `whole` says that every column moved alike.
# The row below the filter is empty in A:E, or Excel takes adjoining rows into the filter.
# `stored` is the range in the saved file.
param([Parameter(Mandatory)][string]$OutDir)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '../../../src/core/scripts/xlsx/excel-own-instance.ps1')
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Read-FilterRef([string]$file) {
	$zip = [System.IO.Compression.ZipFile]::OpenRead($file)
	try {
		$reader = [System.IO.StreamReader]::new($zip.GetEntry('xl/worksheets/sheet1.xml').Open())
		$xml = $reader.ReadToEnd(); $reader.Dispose()
		$match = [regex]::Match($xml, '<autoFilter ref="([^"]+)"')
		if ($match.Success) { $match.Groups[1].Value } else { '' }
	} finally { $zip.Dispose() }
}
$states = @(
	@{ name = 'all-shown'; hide = @(); manual = @() }, @{ name = 'some-hidden'; hide = @(4, 6); manual = @() },
	@{ name = 'last-hidden'; hide = @(7); manual = @() }, @{ name = 'body-hidden'; hide = @(3, 4, 5, 6, 7); manual = @() },
	@{ name = 'manual-below'; hide = @(6, 7); manual = @(8, 9) }, @{ name = 'manual-inside'; hide = @(6); manual = @(5) }
)
$bands = @{
	2 = @('C5:C9', 'C3:C9', 'C7:C9', 'AA6:AA9', 'A5:C9', 'B3:D9', 'E5:E8', 'C8:C9', 'C9', 'C11', 'A10:C11', 'E9:E10',
		'E1', 'A1', 'C1', 'C5:C6', 'C6:C7', 'C3:C7', 'E5:E6', 'B5:D7')
	5 = @('A1', 'A2:A3', 'C2', 'C2:C3', 'E2:E4', 'B3:D3', 'A1:E2')
}
$columns = @('A', 'B', 'C', 'D', 'E', 'AA')
$temp = Join-Path ([System.IO.Path]::GetTempPath()) ("filter-up-" + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory $temp)
$own = Start-OwnExcel
$excel = $own.App
$cases = @()
try {
	foreach ($top in 2, 5) {
		foreach ($state in $states) {
			foreach ($band in $bands[$top]) {
				$wb = $excel.Workbooks.Add(-4167)
				$ws = $wb.Worksheets.Item(1)
				$shift = $top - 2
				foreach ($column in $columns) { for ($row = 1; $row -le 15; $row++) { $ws.Range("$column$row").Value2 = [double]$row } }
				for ($row = 3; $row -le 7; $row++) { $ws.Range("B$($row + $shift)").Formula = [string]$(if ($state.hide -contains $row) { 'Hide' } else { 'Keep' }) }
				[void]$ws.Range("A$(8 + $shift):E$(8 + $shift)").ClearContents()
				[void]$ws.Range("B${top}:D$($top + 5)").AutoFilter(1, '=Keep')
				# Above a lower filter the rows hidden by hand are the first two of the sheet.
				$manual = @($state.manual | ForEach-Object { if ($top -eq 5) { $_ - $state.manual[0] + 2 } else { $_ } })
				foreach ($row in $manual) { $ws.Rows.Item($row).Hidden = $true }
				$was = @(1..15 | Where-Object { $ws.Rows.Item($_).Hidden })
				$failed = $null
				try { [void]$ws.Range($band).Delete(-4162) } catch { $failed = $_.Exception.Message }
				$file = Join-Path $temp "$($cases.Count).xlsx"
				$wb.SaveCopyAs($file)
				$rows = @(1..15 | ForEach-Object { [int]$ws.Range("AA$_").Value2 })
				$whole = $true
				foreach ($column in 'A', 'C', 'D', 'E') {
					for ($row = 1; $row -le 15; $row++) {
						$is = [int]$ws.Range("$column$row").Value2
						if ($is -ne $rows[$row - 1] -and -not ($is -eq 0 -and $rows[$row - 1] -eq 8 + $shift)) { $whole = $false }
					}
				}
				$cases += [ordered]@{ top = $top; state = $state.name; hide = @($state.hide | ForEach-Object { $_ + $shift }); manual = $manual; band = $band
					was = $was; error = $failed; stored = (Read-FilterRef $file); whole = $whole; rows = $rows
					hidden = @(1..15 | Where-Object { $ws.Rows.Item($_).Hidden }) }
				$wb.Close($false)
			}
		}
	}
	$lines = $cases | ForEach-Object { "`t`t" + ($_ | ConvertTo-Json -Depth 5 -Compress) }
	"{`n`t`"excel`": `"$($excel.Version) build $($excel.Build)`",`n`t`"cases`": [`n$($lines -join ",`n")`n`t]`n}" | Set-Content (Join-Path $OutDir 'excel-filter-shift-up.json')
} finally {
	Stop-OwnExcel $own
	Remove-Item -LiteralPath $temp -Recurse -Force
}
