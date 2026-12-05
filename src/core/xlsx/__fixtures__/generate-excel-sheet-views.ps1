# Generates excel-sheet-views.xlsx with real Excel: a sheet "Views" with data in A1:C6, an ActiveX
# command button and check box (OLEObjects.Add), a second window on the workbook (so the sheet
# has two sheetView elements) and, where this Excel build offers it, a named sheet view "Mine"
# with a sort on column B. Documented COM only.
# Run: pwsh -File generate-excel-sheet-views.ps1 [-Reference <folder for a PDF of the sheet>]
param([string]$Reference = '')
$ErrorActionPreference = 'Stop'
$out = Join-Path $PSScriptRoot 'excel-sheet-views.xlsx'
$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
function Retry([scriptblock]$Action) {
	for ($i = 0; $i -lt 20; $i++) {
		try { return & $Action } catch [Runtime.InteropServices.COMException] {
			if ($_.Exception.HResult -ne -2147418111) { throw }
			Start-Sleep -Milliseconds 500
		}
	}
	throw 'Excel stayed busy'
}
try {
	$excel.Visible = $true
	$wb = Retry { $excel.Workbooks.Add() }
	$ws = $wb.Worksheets.Item(1)
	$ws.Name = 'Views'
	$rows = @(@('Name', 'Score', 'Team'), @('Ann', 7, 'Red'), @('Bob', 3, 'Blue'), @('Cid', 9, 'Red'), @('Dee', 5, 'Blue'), @('Eve', 1, 'Red'))
	for ($r = 0; $r -lt $rows.Count; $r++) {
		for ($c = 0; $c -lt 3; $c++) { $ws.Range("$([char](65 + $c))$($r + 1)").Formula = [string]$rows[$r][$c] }
	}
	$button = Retry { $ws.OLEObjects().Add('Forms.CommandButton.1', [Type]::Missing, $false, $false, [Type]::Missing, [Type]::Missing, [Type]::Missing, 200, 20, 100, 30) }
	$button.Name = 'RunButton'
	$button.Object.Caption = 'Run report'
	$check = Retry { $ws.OLEObjects().Add('Forms.CheckBox.1', [Type]::Missing, $false, $false, [Type]::Missing, [Type]::Missing, [Type]::Missing, 200, 70, 120, 24) }
	$check.Name = 'DoneBox'
	$check.Object.Caption = 'Done'
	$ws.Activate()
	$window = $wb.NewWindow()
	$window.Activate()
	$excel.ActiveWindow.ScrollRow = 3
	$excel.ActiveWindow.Zoom = 85
	try {
		$view = $ws.NamedSheetViews.Add('Mine')
		$view.Activate()
		$ws.Range('A1:C6').Sort($ws.Range('B1'), 2, [Type]::Missing, [Type]::Missing, [Type]::Missing, [Type]::Missing, [Type]::Missing, 1)
		$ws.NamedSheetViews.Item('Mine').Activate()
		$excel.ActiveWindow.SheetViews.Item(1).Sheet | Out-Null
		'named sheet view added'
	} catch { "no named sheet view: $($_.Exception.Message)" }
	if (Test-Path $out) { Remove-Item $out }
	$wb.SaveAs($out, 51)
	if ($Reference) {
		New-Item -ItemType Directory -Force $Reference | Out-Null
		$ws.ExportAsFixedFormat(0, (Join-Path $Reference 'excel-sheet-views.pdf'))
	}
	$wb.Close($false)
} finally {
	$excel.Quit()
	[void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
