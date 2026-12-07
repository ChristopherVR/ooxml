# Generates standard-row-30.xlsb with real Excel (Workbook.SaveAs, xlExcel12 = 50): Calibri 11 as
# the Normal font, every row of the sheet set to 30 pt by hand, US Letter paper with 1 in top and
# bottom margins, and text in A1, A2, A21, A22, A23, A65 and A66. Excel prints 21 rows a page:
# row 22 starts page 2 and A66 is on page 4, where rows printed at the device ratio of the font
# (29.04 pt) would put row 22 on page 1 and A66 on page 3.
# Run: pwsh -File generate-standard-row-xlsb.ps1
$ErrorActionPreference = 'Stop'
$xlsb = Join-Path $PSScriptRoot 'standard-row-30.xlsb'
$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
try {
	$wb = $excel.Workbooks.Add()
	# Leaves the author and the printer name out of the file.
	$wb.RemovePersonalInformation = $true
	$normal = $wb.Styles.Item('Normal').Font
	$normal.Name = 'Calibri'
	$normal.Size = 11
	$ws = $wb.Worksheets.Item(1)
	$ws.Cells.RowHeight = 30
	foreach ($row in 1, 2, 21, 22, 23, 65, 66) { $ws.Range("A$row").Value2 = "A$row" }
	$ws.PageSetup.PaperSize = 1
	$ws.PageSetup.TopMargin = 72
	$ws.PageSetup.BottomMargin = 72
	$wb.SaveAs($xlsb, 50)
	$wb.Close($false)
} finally {
	$excel.Quit()
	[void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
