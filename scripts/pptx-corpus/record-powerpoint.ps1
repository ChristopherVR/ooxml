param(
	[Parameter(Mandatory)][string]$Deck,
	[Parameter(Mandatory)][string]$Pdf
)
$ErrorActionPreference = 'Stop'
if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { throw 'Close PowerPoint before recording.' }

$app = New-Object -ComObject PowerPoint.Application
$presentation = $null
$printOptions = $null
$presentations = $null
$security = $app.AutomationSecurity
$alerts = $app.DisplayAlerts
$binary = Join-Path $app.Path 'POWERPNT.EXE'
$version = (Get-Item -LiteralPath $binary).VersionInfo.FileVersion
$openError = $null
try {
	$app.AutomationSecurity = 3 # msoAutomationSecurityForceDisable
	$app.DisplayAlerts = 1 # ppAlertsNone
	$presentations = $app.Presentations
	try {
		$presentation = $presentations.Open($Deck, -1, 0, 0)
	} catch [System.Runtime.InteropServices.COMException] {
		$openError = '0x{0:X8}' -f $_.Exception.HResult
	}
	if ($presentation) {
		$printOptions = $presentation.PrintOptions
		$printOptions.OutputType = 1 # ppPrintOutputSlides
		$printOptions.PrintHiddenSlides = 0
		$presentation.SaveAs($Pdf, 32) # ppSaveAsPDF
	}
} finally {
	try {
		if ($presentation) { $presentation.Close() }
	} finally {
		foreach ($object in @($printOptions, $presentation, $presentations)) {
			if ($object) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
		}
		try {
			$app.AutomationSecurity = $security
			$app.DisplayAlerts = $alerts
			$app.Quit()
		} finally {
			[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
		}
	}
}
$closing = Get-Process POWERPNT -ErrorAction SilentlyContinue
if ($closing) { $closing | Wait-Process -Timeout 15 }
@{ version = $version; openError = $openError } | ConvertTo-Json -Compress
