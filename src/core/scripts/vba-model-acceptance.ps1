# Manual acceptance check for the VBA project model (`ooxml-core/vba`) in Excel, Word, PowerPoint and
# Visio (not run in CI; needs desktop Office on Windows with "Trust access to the VBA project object
# model" already on for each product checked).
#
#   pwsh -File scripts/vba-model-acceptance.ps1 [-Products Excel,Word,PowerPoint,Visio] [-OutDir <folder>]
#
# 1. `bun scripts/vba-model-acceptance-build.ts` edits each committed fixture through the model
#    (Module1's code replaced, a module added, the class module renamed and used) and saves it.
# 2. The product opens the edited file. It fails when the product throws (a file it would repair
#    does not open through COM with alerts off), when the edited code is not what the project holds,
#    or, in Excel, Word and PowerPoint, when running `Module1.Probe` and `Added.Counted` does not
#    return what the edited code computes. Visio runs no macro from COM without a prompt, so there
#    only the code is compared.
#
# The script only reads the trust setting: it never changes it, nor any other Office security
# setting. To run the macros it sets the application's AutomationSecurity to "low" for the
# instance it started (the property lasts as long as that instance; it is not a Trust Center
# setting), opens only the files it built, and closes every application it starts. It never takes
# over an instance that was already running.
param(
	[string[]]$Products = @('Excel', 'Word', 'PowerPoint', 'Visio'),
	[string]$OutDir = (Join-Path ([IO.Path]::GetTempPath()) 'vba-model-acceptance')
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$Products = @($Products | ForEach-Object { $_ -split ',' } | Where-Object { $_ })

if (Test-Path $OutDir) { Remove-Item -Recurse -Force $OutDir }
New-Item -ItemType Directory -Force $OutDir | Out-Null
Push-Location $root
try {
	& bun scripts/vba-model-acceptance-build.ts $OutDir
	if ($LASTEXITCODE -ne 0) { throw "vba-model-acceptance-build.ts failed ($LASTEXITCODE)" }
} finally { Pop-Location }

$files = @{ Excel = 'edited-vba-excel.xlsm'; Word = 'edited-vba-word.docm'; PowerPoint = 'edited-vba-powerpoint.pptm'; Visio = 'edited-vba-visio.vsdm' }
$processes = @{ Excel = 'EXCEL'; Word = 'WINWORD'; PowerPoint = 'POWERPNT'; Visio = 'VISIO' }
$results = @()

function Get-Code($project, $name) {
	$module = $project.VBComponents.Item($name).CodeModule
	if ($module.CountOfLines -eq 0) { return '' }
	return $module.Lines(1, $module.CountOfLines)
}

foreach ($product in $Products) {
	$trust = Get-ItemProperty -Path "HKCU:\Software\Microsoft\Office\16.0\$product\Security" -Name AccessVBOM -ErrorAction SilentlyContinue
	if ($null -eq $trust -or $trust.AccessVBOM -ne 1) {
		$results += [pscustomobject]@{ Product = $product; Status = 'SKIP'; Detail = 'Trust access to the VBA project object model is off; this script never changes it' }
		continue
	}
	$before = @(Get-Process $processes[$product] -ErrorAction SilentlyContinue | ForEach-Object Id)
	$app = New-Object -ComObject $(if ($product -eq 'Visio') { 'Visio.InvisibleApp' } else { "$product.Application" })
	$started = @(Get-Process $processes[$product] -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id })
	if ($started.Count -eq 0) {
		[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
		$results += [pscustomobject]@{ Product = $product; Status = 'SKIP'; Detail = 'COM returned an instance that was already running' }
		continue
	}
	$path = Join-Path $OutDir $files[$product]
	$file = $null
	$status = 'OK'
	$detail = ''
	try {
		switch ($product) {
			'Excel' {
				$app.Visible = $false; $app.DisplayAlerts = $false
				$app.AutomationSecurity = 1 # msoAutomationSecurityLow, this instance only
				$file = $app.Workbooks.Open($path, 0, $true) # no link updates, read-only
			}
			'Word' {
				$app.Visible = $false; $app.DisplayAlerts = 0
				$app.AutomationSecurity = 1
				# FileName, ConfirmConversions, ReadOnly, AddToRecentFiles. Word runs no macro of a
				# document opened with Visible false.
				$file = $app.Documents.Open($path, $false, $true, $false)
			}
			'PowerPoint' {
				$app.DisplayAlerts = 1
				$app.AutomationSecurity = 1
				$file = $app.Presentations.Open($path, -1, 0, 0) # read-only, no window
			}
			'Visio' {
				$app.EventsEnabled = 0; $app.AlertResponse = 7
				$file = $app.Documents.OpenEx($path, 2 + 128) # read-only, macros disabled
			}
		}
		$project = $file.VBProject
		$names = @($project.VBComponents | ForEach-Object Name)
		foreach ($expected in @('Module1', 'Added', 'Counter')) {
			if ($names -notcontains $expected) { throw "the project has no $expected ($($names -join ', '))" }
		}
		if ($names -contains 'Class1') { throw 'the renamed class module is still Class1' }
		if ((Get-Code $project 'Module1') -notmatch 'Probe = "edited "') { throw 'Module1 does not hold the edited code' }
		if ((Get-Code $project 'Added') -notmatch 'Dim c As New Counter') { throw 'Added does not hold its code' }
		if ($product -eq 'Visio') {
			$detail = 'opened, edited code found (macros not run: Visio prompts)'
		} else {
			$probe = $app.Run('Module1.Probe')
			$counted = $app.Run('Added.Counted')
			if ($probe -ne "edited $([char]0xE9) 42") { throw "Module1.Probe returned '$probe'" }
			if ($counted -ne 42) { throw "Added.Counted returned '$counted'" }
			$detail = "opened, Probe = '$probe', Counted = $counted"
		}
	} catch {
		$status = 'FAIL'; $detail = $_.Exception.Message
	} finally {
		if ($file) {
			switch ($product) {
				'Excel' { $file.Close($false) }
				'Word' { $file.Close(0) | Out-Null }
				default { $file.Close() | Out-Null }
			}
			[void][Runtime.InteropServices.Marshal]::ReleaseComObject($file)
		}
		$app.Quit()
		[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
		[GC]::Collect(); [GC]::WaitForPendingFinalizers()
	}
	$results += [pscustomobject]@{ Product = $product; Status = $status; Detail = $detail }
}

$results | Format-Table -AutoSize | Out-String -Width 200 | Write-Host
$failed = @($results | Where-Object Status -eq 'FAIL')
if ($failed.Count -gt 0) { Write-Host "$($failed.Count) of $($results.Count) products failed." -ForegroundColor Red; exit 1 }
Write-Host 'Every edited project opened without repair and ran.' -ForegroundColor Green
