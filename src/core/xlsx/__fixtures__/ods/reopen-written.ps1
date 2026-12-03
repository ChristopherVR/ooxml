# Reopens review.ods (a workbook our saveOds wrote: a multi-line linked cell and the function name
# mappings of formula-write) in Excel 16 and prints what Excel read: text, links, formulas, results.
$ErrorActionPreference = 'Stop'
$path = Join-Path $PSScriptRoot 'review.ods'
$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
try {
	$wb = $excel.Workbooks.Open($path)
	$ws = $wb.Worksheets.Item(1)
	"B1 text: " + ($ws.Range('B1').Value2 -replace "`n",'|')
	"B1 hyperlinks: " + $ws.Hyperlinks.Count + " " + ($(if ($ws.Hyperlinks.Count) { $ws.Hyperlinks.Item(1).Address } else { '' }))
	for ($r = 1; $r -le 27; $r++) { "{0,2} {1}  => {2}" -f $r, $ws.Cells.Item($r, 4).Formula, $ws.Cells.Item($r, 4).Text }
	$wb.Close($false)
} finally { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
