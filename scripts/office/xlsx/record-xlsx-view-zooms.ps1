# Records how Excel keeps one zoom per view (Normal, Page Layout, Page Break Preview) in the
# sheetView attributes, through the documented COM object model only (ActiveWindow.View and
# ActiveWindow.Zoom). Writes one workbook per shown view (SaveCopyAs) into -OutDir and prints each
# sheetViews element plus the zoom Excel reports for each view after reopening. The fixture
# src/core/xlsx/__fixtures__/excel-view-zooms.xlsx is zoom-plv-current.xlsx from this script.
# Recorded with Excel 16: a view never zoomed opens at 100% (Normal, Page Layout) and 60% (Page
# Break Preview) after the first View switch, and Window.Zoom and Window.View changes leave
# Workbook.Saved True and are not undoable.
param([string]$OutDir = (Join-Path $PSScriptRoot 'view-zooms-out'))
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $OutDir | Out-Null
Add-Type -AssemblyName System.IO.Compression.FileSystem
$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false
$xl.Visible = $false
function Save-Copy($wb, $name) {
	$path = Join-Path $OutDir $name
	if (Test-Path $path) { Remove-Item $path }
	$wb.SaveCopyAs($path)
	$zip = [IO.Compression.ZipFile]::OpenRead($path)
	$reader = New-Object IO.StreamReader($zip.GetEntry('xl/worksheets/sheet1.xml').Open())
	$text = $reader.ReadToEnd(); $reader.Close(); $zip.Dispose()
	"$name : " + [regex]::Match($text, '<sheetViews>.*?</sheetViews>').Value
}
try {
	$wb = $xl.Workbooks.Add()
	$wb.Worksheets.Item(1).Range('A1').Value2 = 'x'
	$w = $wb.Windows.Item(1)
	$w.View = 1; $w.Zoom = 120   # xlNormalView
	$w.View = 3; 'Page Layout opens at ' + $w.Zoom; $w.Zoom = 150   # xlPageLayoutView
	$w.View = 2; 'Page Break Preview opens at ' + $w.Zoom; $w.Zoom = 80   # xlPageBreakPreview
	$w.View = 1; Save-Copy $wb 'zoom-normal-current.xlsx'
	$w.View = 3; Save-Copy $wb 'zoom-plv-current.xlsx'
	$w.View = 2; Save-Copy $wb 'zoom-pbp-current.xlsx'
	$wb.Close($false)
	$wb = $xl.Workbooks.Open((Join-Path $OutDir 'zoom-pbp-current.xlsx'))
	$w = $wb.Windows.Item(1)
	'reopened: view=' + $w.View + ' zoom=' + $w.Zoom
	$w.View = 1; 'reopened Normal zoom=' + $w.Zoom
	$w.View = 3; 'reopened Page Layout zoom=' + $w.Zoom
	$wb.Close($false)
} finally { $xl.Quit() }
