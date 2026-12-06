# Manual acceptance check for the VBA package plumbing in Word, PowerPoint and Visio (not run in CI;
# needs desktop Office on Windows with "Trust access to the VBA project object model" already on
# for the product). Excel has its own: xlsx-vba-acceptance.ps1.
#
#   pwsh -File scripts/office-vba-acceptance.ps1 -Product Word|PowerPoint|Visio [-OutDir <folder>]
#
# 1. The product creates a file with one standard module through COM and saves it macro-enabled.
# 2. `bun scripts/office-vba-acceptance-build.ts` copies that file's vbaProject.bin into a plain
#    document (with the package transform alone, and through the product's save) and removes it
#    from the saved file.
# 3. The product opens each file with macros disabled. A file fails when the product throws (a
#    file it would repair does not open through COM with alerts off), when an added project is not
#    seen (HasVBProject, the module's code in VBProject.VBComponents) or when a removed one still is.
#    Visio has no HasVBProject (every drawing has a ThisDocument project), so only the module's code
#    is looked for; Visio runs no document events while the check has it (EventsEnabled off).
#
# The script only reads the trust setting: it never changes it, nor any other Office security
# setting, and it exits when the setting is off. Macros are never run (AutomationSecurity is
# "force disable"), and the application it starts is closed before it exits.
param(
	[Parameter(Mandatory)][ValidateSet('Word', 'PowerPoint', 'Visio')][string]$Product,
	[string]$OutDir = (Join-Path ([IO.Path]::GetTempPath()) "office-vba-acceptance-$Product")
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)

$trust = Get-ItemProperty -Path "HKCU:\Software\Microsoft\Office\16.0\$Product\Security" -Name AccessVBOM -ErrorAction SilentlyContinue
if ($null -eq $trust -or $trust.AccessVBOM -ne 1) {
	Write-Host "Trust access to the VBA project object model is off for $Product, so COM cannot write the module this check needs. Turn it on in $Product (File > Options > Trust Center) and run again; this script never changes it." -ForegroundColor Yellow
	exit 2
}

if (Test-Path $OutDir) { Remove-Item -Recurse -Force $OutDir }
New-Item -ItemType Directory -Force $OutDir | Out-Null
$word = $Product -eq 'Word'
$visio = $Product -eq 'Visio'
$source = Join-Path $OutDir ($(if ($word) { 'office-saved.docm' } elseif ($visio) { 'office-saved.vsdm' } else { 'office-saved.pptm' }))
$moduleCode = "Public Function AcceptanceProbe() As Long`r`n    AcceptanceProbe = 42`r`nEnd Function"

function Test-Project($file, $expectProject) {
	if (-not $visio -and [bool]$file.HasVBProject -ne $expectProject) { return "HasVBProject is $($file.HasVBProject)" }
	if (-not $expectProject -and -not $visio) { return '' }
	$code = ''
	foreach ($component in $file.VBProject.VBComponents) {
		$lines = $component.CodeModule.CountOfLines
		if ($lines -gt 0) { $code += $component.CodeModule.Lines(1, $lines) }
	}
	$found = $code -match 'AcceptanceProbe = 42'
	if ($expectProject -and -not $found) { return 'the module code is missing' }
	if (-not $expectProject -and $found) { return 'the removed module code is still there' }
	return ''
}

# PowerPoint (and sometimes Word) hands COM a running instance: never take over, or quit, one
# the user has open.
$processName = $(if ($word) { 'WINWORD' } elseif ($visio) { 'VISIO' } else { 'POWERPNT' })
$before = @(Get-Process $processName -ErrorAction SilentlyContinue | ForEach-Object Id)
# Visio's InvisibleApp never shows a window and is always a new instance.
$app = New-Object -ComObject $(if ($visio) { 'Visio.InvisibleApp' } else { "$Product.Application" })
$started = @(Get-Process $processName -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id })
if ($started.Count -eq 0) {
	[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
	Write-Host "COM returned a $Product that was already running; close it and run again (this script never quits an instance it did not start)." -ForegroundColor Yellow
	exit 3
}
$results = @()
try {
	if ($visio) {
		$app.EventsEnabled = 0 # no document events, so no project code runs on open
		$app.AlertResponse = 7 # IDNO to any alert, such as a macro or repair prompt
		$doc = $app.Documents.Add('')
		try {
			$doc.VBProject.VBComponents.Add(1).CodeModule.AddFromString($moduleCode)
			$doc.SaveAs($source) # the .vsdm extension saves a macro-enabled drawing
		} finally { $doc.Close() | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc) }
	} elseif ($word) {
		$app.AutomationSecurity = 3 # msoAutomationSecurityForceDisable: nothing runs on open
		$app.Visible = $false
		$app.DisplayAlerts = 0 # wdAlertsNone
		$doc = $app.Documents.Add()
		try {
			$doc.VBProject.VBComponents.Add(1).CodeModule.AddFromString($moduleCode) # vbext_ct_StdModule
			$doc.SaveAs2($source, 13) # wdFormatXMLDocumentMacroEnabled
		} finally { $doc.Close(0) | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc) }
	} else {
		$app.AutomationSecurity = 3
		$app.DisplayAlerts = 1 # ppAlertsNone
		$pres = $app.Presentations.Add(0) # msoFalse: no window
		try {
			[void]$pres.Slides.Add(1, 12) # ppLayoutBlank
			$pres.VBProject.VBComponents.Add(1).CodeModule.AddFromString($moduleCode)
			$pres.SaveAs($source, 25) # ppSaveAsOpenXMLPresentationMacroEnabled
		} finally { $pres.Close(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pres) }
	}

	Push-Location $root
	try {
		& bun scripts/office-vba-acceptance-build.ts $Product.ToLower() $OutDir $source
		if ($LASTEXITCODE -ne 0) { throw "office-vba-acceptance-build.ts failed ($LASTEXITCODE)" }
	} finally { Pop-Location }

	foreach ($item in Get-ChildItem $OutDir -File | Where-Object { $_.Name -ne (Split-Path -Leaf $source) }) {
		$expectProject = $item.Name -like '*-added.*'
		$file = $null
		$status = 'OK'
		$detail = ''
		try {
			if ($visio) {
				$file = $app.Documents.OpenEx($item.FullName, 2 + 128) # visOpenRO + visOpenMacrosDisabled: no security prompt, nothing runs
				$format = 'opened'
			} elseif ($word) {
				# FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, ..., Visible (arg 10)
				$file = $app.Documents.Open($item.FullName, $false, $true, $false, '', '', $false, '', '', 0, 0, $false)
				$format = "SaveFormat $($file.SaveFormat)"
			} else {
				$file = $app.Presentations.Open($item.FullName, -1, 0, 0) # ReadOnly, not Untitled, no window
				$format = 'opened'
			}
			$problem = Test-Project $file $expectProject
			if ($problem) { $status = 'FAIL'; $detail = $problem }
			elseif ($expectProject) { $detail = "$(if ($visio) { 'module code found' } else { 'HasVBProject, module code found' }), $format" }
			else { $detail = "no VBA project, $format" }
		} catch {
			$status = 'ERROR'; $detail = $_.Exception.Message
		} finally {
			if ($file) {
				if ($word) { $file.Close(0) | Out-Null } else { $file.Close() | Out-Null }
				[void][Runtime.InteropServices.Marshal]::ReleaseComObject($file)
			}
		}
		$results += [pscustomobject]@{ File = $item.Name; Status = $status; Detail = $detail }
	}
} finally {
	$app.Quit()
	[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
	[GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

$results | Format-Table -AutoSize | Out-String -Width 200 | Write-Host
$failed = @($results | Where-Object Status -ne 'OK')
if ($failed.Count -gt 0) { Write-Host "$($failed.Count) of $($results.Count) files failed." -ForegroundColor Red; exit 1 }
Write-Host "All $($results.Count) files opened in $Product without repair." -ForegroundColor Green
