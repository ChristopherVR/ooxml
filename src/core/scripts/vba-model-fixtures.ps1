# Regenerates the macro-enabled fixtures of the VBA project model (src/core/vba/__fixtures__) with
# desktop Office through its documented COM object model (not run in CI; needs Office on Windows
# with "Trust access to the VBA project object model" already on for each product).
#
#   pwsh -File scripts/vba-model-fixtures.ps1 [-Products Excel,Word,PowerPoint,Visio]
#
# Each product creates a new file, adds a standard module (Module1, with a Probe function and a
# Hello macro) and a class module (Class1) through VBProject.VBComponents, and saves it
# macro-enabled. Nothing is run: AutomationSecurity is "force disable" where the product has it.
# The script only reads the trust setting and never changes it, nor any other security setting;
# it refuses an instance COM hands back that it did not start, and quits every one it starts.
param([string[]]$Products = @('Excel', 'Word', 'PowerPoint', 'Visio'))
$ErrorActionPreference = 'Stop'
$Products = @($Products | ForEach-Object { $_ -split ',' } | Where-Object { $_ })
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$out = Join-Path $root 'vba\__fixtures__'
New-Item -ItemType Directory -Force $out | Out-Null

$probe = "Option Explicit`r`n`r`nPublic Function Probe() As String`r`n    Probe = ""caf"" & ChrW(233) & "" "" & CStr(6 * 7)`r`nEnd Function`r`n"
$class = "Option Explicit`r`n`r`nPublic Total As Long`r`n`r`nPublic Sub Add(ByVal n As Long)`r`n    Total = Total + n`r`nEnd Sub`r`n"
$hello = @{
	Excel      = "`r`nPublic Sub Hello()`r`n    Sheet1.Range(""A1"").Value = Probe()`r`nEnd Sub`r`n"
	Word       = "`r`nPublic Sub Hello()`r`n    ActiveDocument.Range.InsertAfter Probe()`r`nEnd Sub`r`n"
	PowerPoint = "`r`nPublic Sub Hello()`r`n    ActivePresentation.Tags.Add ""PROBE"", Probe()`r`nEnd Sub`r`n"
	Visio      = "`r`nPublic Sub Hello()`r`n    ThisDocument.Title = Probe()`r`nEnd Sub`r`n"
}
$processes = @{ Excel = 'EXCEL'; Word = 'WINWORD'; PowerPoint = 'POWERPNT'; Visio = 'VISIO' }
$progIds = @{ Excel = 'Excel.Application'; Word = 'Word.Application'; PowerPoint = 'PowerPoint.Application'; Visio = 'Visio.InvisibleApp' }

function Add-Modules($project, $product) {
	[void]$project.VBComponents.Add(1).CodeModule.AddFromString($probe + $hello[$product]) # vbext_ct_StdModule
	[void]$project.VBComponents.Add(2).CodeModule.AddFromString($class) # vbext_ct_ClassModule
}

foreach ($product in $Products) {
	$trust = Get-ItemProperty -Path "HKCU:\Software\Microsoft\Office\16.0\$product\Security" -Name AccessVBOM -ErrorAction SilentlyContinue
	if ($null -eq $trust -or $trust.AccessVBOM -ne 1) {
		Write-Host "Trust access to the VBA project object model is off for $product; skipped (this script never changes it)." -ForegroundColor Yellow
		continue
	}
	$before = @(Get-Process $processes[$product] -ErrorAction SilentlyContinue | ForEach-Object Id)
	$app = New-Object -ComObject $progIds[$product]
	$started = @(Get-Process $processes[$product] -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id })
	if ($started.Count -eq 0) {
		[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
		Write-Host "COM returned a $product that was already running; skipped (this script never quits an instance it did not start)." -ForegroundColor Yellow
		continue
	}
	try {
		switch ($product) {
			'Excel' {
				$app.DisplayAlerts = $false
				$app.AutomationSecurity = 3 # msoAutomationSecurityForceDisable
				$file = $app.Workbooks.Add()
				Add-Modules $file.VBProject $product
				$file.SaveAs((Join-Path $out 'vba-excel.xlsm'), 52) # xlOpenXMLWorkbookMacroEnabled
				$file.Close($false)
			}
			'Word' {
				$app.AutomationSecurity = 3
				$app.Visible = $false
				$app.DisplayAlerts = 0
				$file = $app.Documents.Add()
				Add-Modules $file.VBProject $product
				$file.SaveAs2((Join-Path $out 'vba-word.docm'), 13) # wdFormatXMLDocumentMacroEnabled
				$file.Close(0)
			}
			'PowerPoint' {
				$app.AutomationSecurity = 3
				$app.DisplayAlerts = 1 # ppAlertsNone
				$file = $app.Presentations.Add(0)
				[void]$file.Slides.Add(1, 12) # ppLayoutBlank
				Add-Modules $file.VBProject $product
				$file.SaveAs((Join-Path $out 'vba-powerpoint.pptm'), 25) # ppSaveAsOpenXMLPresentationMacroEnabled
				$file.Close()
			}
			'Visio' {
				$app.EventsEnabled = 0
				$app.AlertResponse = 7
				$file = $app.Documents.Add('')
				Add-Modules $file.VBProject $product
				$file.SaveAs((Join-Path $out 'vba-visio.vsdm'))
				$file.Close()
			}
		}
		[void][Runtime.InteropServices.Marshal]::ReleaseComObject($file)
		Write-Host "$product fixture written." -ForegroundColor Green
	} finally {
		$app.Quit()
		[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
		[GC]::Collect(); [GC]::WaitForPendingFinalizers()
	}
}
