[CmdletBinding(DefaultParameterSetName = 'Original')]
param(
	[Parameter(Mandatory, ParameterSetName = 'Original')][string]$Documents,
	[Parameter(Mandatory, ParameterSetName = 'RoundTrip')][string]$RoundTripRun,
	[Parameter(Mandatory)][string]$References,
	[string]$Manifest = (Join-Path $PSScriptRoot 'sample.json'),
	[ValidateRange(0, 2147483647)][int]$Limit = 0
)
$ErrorActionPreference = 'Stop'
if (Get-Process EXCEL -ErrorAction SilentlyContinue) { throw 'Close Excel before recording references.' }

$sample = Get-Content -Raw -LiteralPath $Manifest | ConvertFrom-Json
$entries = @($sample.workbooks)
if ($Limit -gt 0) { $entries = @($entries | Select-Object -First $Limit) }
if ($entries.Count -eq 0) { throw 'The manifest has no workbooks.' }
$run = if ($RoundTripRun) {
	Get-Content -Raw -LiteralPath (Join-Path $RoundTripRun 'report.json') | ConvertFrom-Json -AsHashtable
}
$null = New-Item -ItemType Directory -Force -Path $References
$References = (Resolve-Path -LiteralPath $References).Path

function Get-RepairLogs {
	Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Filter 'error*.xml' -ErrorAction SilentlyContinue |
		ForEach-Object FullName
}

$excel = New-Object -ComObject Excel.Application
$failed = 0
try {
	$previousSecurity = $excel.AutomationSecurity
	$previousEvents = $excel.EnableEvents
	$excel.Visible = $false
	$excel.DisplayAlerts = $false
	$excel.AutomationSecurity = 3 # msoAutomationSecurityForceDisable
	$excel.EnableEvents = $false
	$version = "$($excel.Version) build $($excel.Build)"
	if (-not $excel.Version -or -not $excel.Build) { throw 'Could not identify the Excel version and build.' }
	Write-Host "Excel $version"
	foreach ($entry in $entries) {
		$id = [string]$entry.id
		if ($id -cnotmatch '^[a-z0-9][a-z0-9-]{0,78}$' -or $entry.sha256 -cnotmatch '^[a-f0-9]{64}$') {
			throw 'Invalid workbook ID or digest.'
		}
		$expected = [string]$entry.sha256
		$folder = $Documents
		if ($run) {
			$case = $run.cases[$id]
			if ($null -eq $case -or $case.sha256 -cne $expected -or $case.roundtrip.sha256 -cnotmatch '^[a-f0-9]{64}$') {
				$failed++
				Write-Warning "${id}: No round-tripped workbook verified by the run report."
				continue
			}
			$expected = $case.roundtrip.sha256
			$folder = Join-Path $RoundTripRun $id
		}
		$workbook = $null
		$stage = 'input'
		try {
			$source = (Resolve-Path -LiteralPath (Join-Path $folder "$id.xlsx")).Path
			if ((Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash -ne $expected) {
				throw 'The XLSX differs from its recorded digest.'
			}
			$pdf = Join-Path $References "$id.pdf"
			$metadata = Join-Path $References "$id.json"
			if (Test-Path -LiteralPath $metadata) {
				$facts = Get-Content -Raw -LiteralPath $metadata | ConvertFrom-Json
				if ($facts.engine -cne 'excel' -or $facts.version -cne $version -or
					$facts.sourceSha256 -cne $expected) {
					throw 'Use a fresh reference directory for a different workbook, PDF or Excel build.'
				}
				if (-not $facts.error) {
					if ($facts.pdfSha256 -ne (Get-FileHash -LiteralPath $pdf -Algorithm SHA256).Hash) {
						throw 'The reference PDF differs from its recorded bytes.'
					}
					continue
				}
			}
			Write-Host "Recording $id"
			$before = @(Get-RepairLogs)
			# Normal load, never update links, and open read-only. Supplying a password avoids an interactive prompt.
			$missing = [Type]::Missing
			$stage = 'open'
			$workbook = $excel.Workbooks.Open($source, 0, $true, $missing, 'no-password', 'no-password', $true)
			$repair = @(Get-RepairLogs | Where-Object { $before -notcontains $_ })
			if ($repair.Count -or $excel.ActiveWindow.Caption -match 'Repaired') { throw 'Excel repaired the workbook.' }
			$sheets = @(foreach ($sheet in $workbook.Sheets) {
				$state = switch ([int]$sheet.Visible) {
					-1 { 'visible' }
					0 { 'hidden' }
					2 { 'veryHidden' }
					default { throw "Unknown sheet visibility for $($sheet.Name)." }
				}
				@{ name = [string]$sheet.Name; state = $state }
			})
			$temporary = Join-Path $References "$id.partial.pdf"
			$stage = 'export'
			$workbook.ExportAsFixedFormat(0, $temporary, 0, $true, $false)
			$facts = [ordered]@{
				engine = 'excel'
				version = $version
				sourceSha256 = $expected
				pdfSha256 = (Get-FileHash -LiteralPath $temporary -Algorithm SHA256).Hash.ToLowerInvariant()
				sheets = $sheets
			} | ConvertTo-Json -Depth 4
			$stage = 'write'
			[IO.File]::WriteAllText("$metadata.partial", $facts)
			Move-Item -LiteralPath $temporary -Destination $pdf -Force
			Move-Item -LiteralPath "$metadata.partial" -Destination $metadata -Force
		} catch {
			$failed++
			Write-Warning "${id}: $($_.Exception.Message)"
			if ($stage -in 'open', 'export') {
				$facts = @{
					engine = 'excel'
					version = $version
					sourceSha256 = $expected
					stage = $stage
					error = $_.Exception.Message
				} | ConvertTo-Json
				[IO.File]::WriteAllText("$metadata.partial", $facts)
				Move-Item -LiteralPath "$metadata.partial" -Destination $metadata -Force
			}
		} finally {
			if ($workbook) {
				$workbook.Close($false)
				[void][Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
			}
		}
	}
} finally {
	try {
		if ($null -ne $previousSecurity) { $excel.AutomationSecurity = $previousSecurity }
		if ($null -ne $previousEvents) { $excel.EnableEvents = $previousEvents }
	} finally {
		$excel.Quit()
		[void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
	}
}
if ($failed) { exit 1 }
