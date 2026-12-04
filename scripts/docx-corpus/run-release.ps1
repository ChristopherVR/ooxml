param(
	[Parameter(Mandatory)][string]$Cache,
	[Parameter(Mandatory)][string]$Output,
	[switch]$Promote,
	# Promote despite page regressions when every document compares and no corpus total is worse.
	[switch]$AcceptRegressions
)

$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $false
$Cache = (Resolve-Path -LiteralPath $Cache).Path
$Output = [IO.Path]::GetFullPath($Output)
# Each run uses a fresh directory so stale browser downloads cannot satisfy a failed test.
$null = New-Item -ItemType Directory -Path $Output
$env:OOXML_DOCX_CORPUS_CACHE = $Cache
$env:OOXML_DOCX_CORPUS_VIEWER_OUTPUT = Join-Path $Output 'viewer'
$env:OOXML_DOCX_CORPUS_LIMIT = $null
$env:OOXML_DOCX_CORPUS_MANIFEST = $null
$compare = Join-Path $PSScriptRoot 'compare.py'
$references = Join-Path $Cache 'references'
$bundle = Join-Path $Cache 'release-baseline.json'
$headlessReport = Join-Path $Output 'headless-report.json'
$viewerReport = Join-Path $Output 'viewer-report.json'

$headlessOptions = @('--documents', (Join-Path $Cache 'documents'), '--require-reference-metadata')
$viewerOptions = @('--viewer-layout', '--require-reference-metadata')
$fonts = Join-Path $Cache 'fonts.json'
if (Test-Path -LiteralPath $fonts) { $headlessOptions += @('--fonts', $fonts) }

if (Test-Path -LiteralPath $bundle) {
	$baseline = Get-Content -Raw -LiteralPath $bundle | ConvertFrom-Json -AsHashtable
	if (-not $baseline.headless -or -not $baseline.viewer -or $baseline.headless.revision -ne $baseline.viewer.revision) {
		throw 'The release baseline must contain both reports from the same revision.'
	}
	$headlessBaseline = Join-Path $Output 'headless-baseline.json'
	$viewerBaseline = Join-Path $Output 'viewer-baseline.json'
	[IO.File]::WriteAllText($headlessBaseline, ($baseline.headless | ConvertTo-Json -Depth 12 -Compress))
	[IO.File]::WriteAllText($viewerBaseline, ($baseline.viewer | ConvertTo-Json -Depth 12 -Compress))
	$headlessOptions += @('--baseline', $headlessBaseline)
	$viewerOptions += @('--baseline', $viewerBaseline)
} else {
	Write-Host 'No release baseline is present. This run measures the initial Word comparison.'
}

python $compare $references (Join-Path $Output 'headless') $headlessReport @headlessOptions
$headlessExit = $LASTEXITCODE

bun run build
if ($LASTEXITCODE) { exit $LASTEXITCODE }
bun run --cwd src/ui build
if ($LASTEXITCODE) { exit $LASTEXITCODE }
Push-Location viewers/docx
try {
	bun x playwright install chromium
	if ($LASTEXITCODE) { exit $LASTEXITCODE }
	bun run test:browser public-corpus.spec.ts --workers=2
	$browserExit = $LASTEXITCODE
} finally {
	Pop-Location
}

python $compare $references $env:OOXML_DOCX_CORPUS_VIEWER_OUTPUT $viewerReport @viewerOptions
$viewerExit = $LASTEXITCODE
if ($browserExit) { exit 1 }
if ($headlessExit -or $viewerExit) {
	if (-not ($AcceptRegressions -and $Promote -and $baseline)) { exit 1 }
	foreach ($kind in 'headless', 'viewer') {
		$path = if ($kind -eq 'headless') { $headlessReport } else { $viewerReport }
		$report = Get-Content -Raw -LiteralPath $path | ConvertFrom-Json -AsHashtable
		$before = $baseline[$kind]
		$problems = @()
		if ($report.compared + $report.knownLoadFailures -ne $report.total) { $problems += 'not every document compared' }
		foreach ($key in 'samePageCount', 'sameLines') {
			if ($report[$key] -lt $before[$key]) { $problems += "$key fell from $($before[$key]) to $($report[$key])" }
		}
		if ($report.meanPixelDifference -gt $before.meanPixelDifference) {
			$problems += "meanPixelDifference rose from $($before.meanPixelDifference) to $($report.meanPixelDifference)"
		}
		if ($problems) {
			Write-Host "::error::The $kind comparison cannot be accepted: $($problems -join '; ')."
			exit 1
		}
		Write-Host "::warning::Accepting $($report.regressions.Count) $kind page regressions against $($before.revision). samePageCount $($before.samePageCount) -> $($report.samePageCount), sameLines $($before.sameLines) -> $($report.sameLines), meanPixelDifference $($before.meanPixelDifference) -> $($report.meanPixelDifference)."
	}
}

if ($Promote) {
	$next = [ordered]@{
		headless = Get-Content -Raw -LiteralPath $headlessReport | ConvertFrom-Json -AsHashtable
		viewer = Get-Content -Raw -LiteralPath $viewerReport | ConvertFrom-Json -AsHashtable
	}
	[IO.File]::WriteAllText("$bundle.partial", ($next | ConvertTo-Json -Depth 12 -Compress))
	[IO.File]::Move("$bundle.partial", $bundle, $true)
	Write-Host "Saved the successful comparison for $($next.headless.revision) as the next release baseline."
}

# The comparisons above leave their exit code in $LASTEXITCODE, and the Actions pwsh wrapper exits
# with it: an accepted run whose checks passed must end successfully, or the promote job never runs.
exit 0
