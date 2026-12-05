# Manual acceptance check for the VBA package plumbing (not run in CI; needs desktop Excel on
# Windows with "Trust access to the VBA project object model" already on).
#
#   pwsh -File scripts/xlsx-vba-acceptance.ps1 [-OutDir <folder>]
#
# 1. Excel creates a workbook with one standard module through COM and saves it as .xlsm.
# 2. `bun scripts/xlsx-vba-acceptance-build.ts` copies that workbook's vbaProject.bin into a plain
#    .xlsx (with the package transform alone, and through saveXlsx) and removes it from the .xlsm.
# 3. Excel opens each file with macros disabled. A file fails when Excel throws, a repair log
#    appears or the caption says "Repaired", when an added project is not seen (HasVBProject, the
#    module's code) or when a removed one still is.
#
# The script only reads the trust setting: it never changes it, nor any other Office security
# setting, and it exits when the setting is off. Macros are never run (AutomationSecurity is
# "force disable"), and the Excel it starts is closed before it exits.
param([string]$OutDir = (Join-Path ([IO.Path]::GetTempPath()) 'xlsx-vba-acceptance'))
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)

$trust = Get-ItemProperty -Path 'HKCU:\Software\Microsoft\Office\16.0\Excel\Security' -Name AccessVBOM -ErrorAction SilentlyContinue
if ($null -eq $trust -or $trust.AccessVBOM -ne 1) {
	Write-Host 'Trust access to the VBA project object model is off for Excel, so COM cannot write the module this check needs. Turn it on in Excel (File > Options > Trust Center) and run again; this script never changes it.' -ForegroundColor Yellow
	exit 2
}

if (Test-Path $OutDir) { Remove-Item -Recurse -Force $OutDir }
New-Item -ItemType Directory -Force $OutDir | Out-Null
$source = Join-Path $OutDir 'excel-saved.xlsm'
$moduleCode = "Public Function AcceptanceProbe() As Long`r`n    AcceptanceProbe = 42`r`nEnd Function"
function Get-RepairLogs { Get-ChildItem ([IO.Path]::GetTempPath()) -Filter 'error*.xml' -ErrorAction SilentlyContinue | ForEach-Object FullName }

$excel = New-Object -ComObject Excel.Application
$results = @()
try {
	$excel.DisplayAlerts = $false
	$excel.AutomationSecurity = 3 # msoAutomationSecurityForceDisable: nothing runs on open
	$wb = $excel.Workbooks.Add()
	try {
		$module = $wb.VBProject.VBComponents.Add(1) # vbext_ct_StdModule
		$module.CodeModule.AddFromString($moduleCode)
		$wb.SaveAs($source, 52) # xlOpenXMLWorkbookMacroEnabled
	} finally { $wb.Close($false) | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }

	Push-Location $root
	try {
		& bun scripts/xlsx-vba-acceptance-build.ts $OutDir $source
		if ($LASTEXITCODE -ne 0) { throw "xlsx-vba-acceptance-build.ts failed ($LASTEXITCODE)" }
	} finally { Pop-Location }

	foreach ($file in Get-ChildItem $OutDir -File | Where-Object { $_.Name -ne 'excel-saved.xlsm' }) {
		$expectProject = $file.Name -like '*-added.*'
		$before = @(Get-RepairLogs)
		$wb = $null
		$status = 'OK'
		$detail = ''
		try {
			$wb = $excel.Workbooks.Open($file.FullName, 0, $true)
			$after = @(Get-RepairLogs | Where-Object { $before -notcontains $_ })
			if ($after.Count -gt 0) { $status = 'REPAIRED'; $detail = $after -join ', ' }
			elseif ([string]$excel.Caption -match 'Repaired') { $status = 'REPAIRED'; $detail = $excel.Caption }
			elseif ([bool]$wb.HasVBProject -ne $expectProject) {
				$status = 'FAIL'; $detail = "HasVBProject is $($wb.HasVBProject)"
			} elseif ($expectProject) {
				$code = ''
				foreach ($component in $wb.VBProject.VBComponents) {
					$lines = $component.CodeModule.CountOfLines
					if ($lines -gt 0) { $code += $component.CodeModule.Lines(1, $lines) }
				}
				if ($code -notmatch 'AcceptanceProbe = 42') { $status = 'FAIL'; $detail = 'the module code is missing' }
				else { $detail = "HasVBProject, module code found, FileFormat $($wb.FileFormat)" }
			} else { $detail = "no VBA project, FileFormat $($wb.FileFormat)" }
		} catch {
			$status = 'ERROR'; $detail = $_.Exception.Message
		} finally {
			if ($wb) { $wb.Close($false) | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }
		}
		$results += [pscustomobject]@{ File = $file.Name; Status = $status; Detail = $detail }
	}
} finally {
	$excel.Quit()
	[void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
	[GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

$results | Format-Table -AutoSize | Out-String -Width 200 | Write-Host
$failed = @($results | Where-Object Status -ne 'OK')
if ($failed.Count -gt 0) { Write-Host "$($failed.Count) of $($results.Count) workbooks failed." -ForegroundColor Red; exit 1 }
Write-Host "All $($results.Count) workbooks opened in Excel without repair." -ForegroundColor Green
