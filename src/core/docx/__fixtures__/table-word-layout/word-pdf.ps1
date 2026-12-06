# Exports each fixture to PDF with Word 16 (own hidden instance; closes only its own documents).
param([string]$Filter = '*')
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
function Retry([scriptblock]$Action) {
	for ($i = 0; $i -lt 20; $i++) {
		try { return & $Action } catch {
			if ($_.Exception.HResult -eq -2147418111 -or $_.Exception.Message -match 'RPC_E_CALL_REJECTED|0x80010001') { Start-Sleep -Milliseconds 500; continue }
			throw
		}
	}
	throw 'Word kept rejecting calls'
}
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$word.UserName = 'Test User'
$word.UserInitials = 'TU'
try {
	foreach ($file in Get-ChildItem "$root\fixtures\$Filter.docx") {
		$doc = $null
		try {
			$doc = Retry { $word.Documents.Open([string]$file.FullName, $false, $true, $false) }
			$out = Join-Path "$root\word" ($file.BaseName + '.pdf')
			Retry { $doc.ExportAsFixedFormat($out, 17) } | Out-Null
			$pages = Retry { $doc.ComputeStatistics(2) }
			"$($file.BaseName) pages=$pages"
		} catch { "$($file.BaseName) ERROR $($_.Exception.Message)" }
		finally { if ($doc) { Retry { $doc.Close(0) } | Out-Null } }
	}
} finally {
	if ($word.Documents.Count -eq 0) { $word.Quit(0) }
}
