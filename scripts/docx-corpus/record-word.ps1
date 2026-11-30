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
$previous = $null
try {
	$previous = @{
		AutomationSecurity = $word.AutomationSecurity
		UpdateLinksAtOpen = $word.Options.UpdateLinksAtOpen
		UpdateLinksAtPrint = $word.Options.UpdateLinksAtPrint
		UpdateFieldsAtPrint = $word.Options.UpdateFieldsAtPrint
	}
	$word.Visible = $false
	$word.DisplayAlerts = 0
	$word.AutomationSecurity = 3
	$word.Options.UpdateLinksAtOpen = $false
	$word.Options.UpdateLinksAtPrint = $false
	$word.Options.UpdateFieldsAtPrint = $false
	$wordVersion = [string]$word.Version
	$wordBuild = [string]$word.Build
	if (-not $wordVersion -or -not $wordBuild) { throw 'Could not identify the Word version and build.' }
	Write-Host "Word $wordVersion, build $wordBuild"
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
			$metadata = Join-Path $References "$id.json"
			if (Test-Path -LiteralPath $metadata) {
				$recorded = Get-Content -Raw -LiteralPath $metadata | ConvertFrom-Json
				if ($recorded.sourceSha256 -cne $entry.sha256 -or
					$recorded.wordVersion -cne $wordVersion -or $recorded.wordBuild -cne $wordBuild -or
					$recorded.pdfSha256 -ne (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash) {
					throw 'The reference cache has different source bytes, PDF bytes, or a different Word build. Use a new reference directory.'
				}
				continue
			}
			Write-Host "Recording $id"
			$doc = $word.Documents.Open($source, $false, $true, $false)
			# Word blocks explicit repagination for documents locked for editing. PDF export still paginates.
			$repaginated = $doc.ProtectionType -ne 3 # wdAllowOnlyReading
			if ($repaginated) { $doc.Repaginate() }
			$temporary = Join-Path $References "$id.partial.pdf"
			$doc.ExportAsFixedFormat($temporary, 17)
			$facts = [ordered]@{
				sourceSha256 = $entry.sha256
				pdfSha256 = (Get-FileHash -LiteralPath $temporary -Algorithm SHA256).Hash.ToLowerInvariant()
				wordVersion = $wordVersion
				wordBuild = $wordBuild
				wordOpenMode = 'read-only'
				wordRepaginated = $repaginated
			} | ConvertTo-Json
			[IO.File]::WriteAllText("$metadata.partial", $facts)
			Move-Item -LiteralPath $temporary -Destination $target -Force
			Move-Item -LiteralPath "$metadata.partial" -Destination $metadata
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
	try {
		if ($previous) {
			$word.AutomationSecurity = $previous.AutomationSecurity
			$word.Options.UpdateLinksAtOpen = $previous.UpdateLinksAtOpen
			$word.Options.UpdateLinksAtPrint = $previous.UpdateLinksAtPrint
			$word.Options.UpdateFieldsAtPrint = $previous.UpdateFieldsAtPrint
		}
	} finally {
		$word.Quit(0)
		[void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
	}
}
if ($failed) { exit 1 }
