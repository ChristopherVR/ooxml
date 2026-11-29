param(
	[Parameter(Mandatory)][string]$Documents,
	[Parameter(Mandatory)][string]$References,
	[string]$Manifest = (Join-Path $PSScriptRoot 'sample.json'),
	[int]$Limit = 0
)
$ErrorActionPreference = 'Stop'
if ($Limit -lt 0) { throw 'Limit must be zero or greater.' }
if (Get-Process WINWORD -ErrorAction SilentlyContinue) { throw 'Close Word before recording references.' }

$sample = Get-Content -Raw -LiteralPath $Manifest | ConvertFrom-Json
$entries = @($sample.documents)
if ($Limit -gt 0) { $entries = @($entries | Select-Object -First $Limit) }
if ($entries.Count -eq 0) { throw 'The manifest has no documents.' }
$null = New-Item -ItemType Directory -Force -Path $References
$References = (Resolve-Path -LiteralPath $References).Path
$word = New-Object -ComObject Word.Application
$failed = 0
try {
	$word.Visible = $false
	$word.DisplayAlerts = 0
	$word.AutomationSecurity = 3
	$word.Options.UpdateLinksAtOpen = $false
	$word.Options.UpdateLinksAtPrint = $false
	$word.Options.UpdateFieldsAtPrint = $false
	Write-Host "Word $($word.Version), build $($word.Build)"
	foreach ($entry in $entries) {
		$id = [string]$entry.id
		if ($id -cnotmatch '^[a-f0-9]{64}$' -or $entry.sha256 -cnotmatch '^[a-f0-9]{64}$') {
			throw 'The document ID and download digest must be SHA-256 strings.'
		}
		$doc = $null
		try {
			$source = (Resolve-Path -LiteralPath (Join-Path $Documents "$id.docx")).Path
			if ((Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash -ne $entry.sha256) {
				throw 'The DOCX differs from its pinned content.'
			}
			$target = Join-Path $References "$id.pdf"
			if (Test-Path -LiteralPath $target) { continue }
			$doc = $word.Documents.Open($source, $false, $true, $false)
			$doc.Repaginate()
			$temporary = Join-Path $References "$id.partial.pdf"
			$doc.ExportAsFixedFormat($temporary, 17)
			Move-Item -LiteralPath $temporary -Destination $target
		} catch {
			$failed++
			Write-Warning "${id}: $($_.Exception.Message)"
		} finally {
			if ($doc) {
				$doc.Close(0)
				[void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
			}
		}
	}
} finally {
	$word.Quit(0)
	[void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}
if ($failed) { exit 1 }
