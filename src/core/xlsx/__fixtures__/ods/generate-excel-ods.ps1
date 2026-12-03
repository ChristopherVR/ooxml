# Generates excel-features.ods with real Excel (Workbook.SaveAs, xlOpenDocumentSpreadsheet = 60):
# two sheets with typed values, formulas, styles, number formats, merges, sizes, hidden rows and
# columns, a defined name, a note and frozen panes. Run: pwsh -File generate-excel-ods.ps1
# Optional -Reopen <file.ods> opens an .ods this repository wrote and prints what Excel reads.
param([string]$Reopen = '')
$ErrorActionPreference = 'Stop'
$out = Join-Path $PSScriptRoot 'excel-features.ods'
$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
try {
	if ($Reopen) {
		$wb = $excel.Workbooks.Open((Resolve-Path $Reopen).Path)
		foreach ($ws in $wb.Worksheets) {
			"SHEET $($ws.Name) visible=$($ws.Visible) used=$($ws.UsedRange.Address())"
			foreach ($c in $ws.UsedRange.Cells) {
				if ($c.Formula -ne '' -or $c.MergeCells) {
					"  $($c.Address($false,$false)) v=[$($c.Value2)] f=[$($c.Formula)] t=[$($c.Text)] nf=[$($c.NumberFormat)] b=$($c.Font.Bold) i=$($c.Font.Italic) col=$($c.Font.Color) fill=$($c.Interior.Color) merge=$($c.MergeCells) w=$($c.ColumnWidth) h=$($c.RowHeight)"
				}
			}
		}
		foreach ($n in $wb.Names) { "NAME $($n.Name) -> $($n.RefersTo)" }
		$wb.Close($false)
		return
	}
	$wb = $excel.Workbooks.Add()
	$ws = $wb.Worksheets.Item(1)
	$ws.Name = 'Data'
	$two = $wb.Worksheets.Add([Type]::Missing, $ws)
	$two.Name = 'Notes'
	$ws.Activate()
	$ws.Range('A1').Value2 = 'Item'; $ws.Range('B1').Value2 = 'Qty'; $ws.Range('C1').Value2 = 'Price'
	$ws.Range('D1').Value2 = 'Total'; $ws.Range('E1').Value2 = 'Date'; $ws.Range('F1').Value2 = 'Done'
	$ws.Range('A1:F1').Font.Bold = $true
	$ws.Range('A1:F1').Interior.Color = 0x00C0FF
	$ws.Range('A2').Value2 = 'Apple'; $ws.Range('B2').Value2 = 3; $ws.Range('C2').Value2 = 1.25
	$ws.Range('A3').Value2 = "Pear`nHalf"; $ws.Range('B3').Value2 = 5; $ws.Range('C3').Value2 = 0.8
	$ws.Range('A4').Value2 = 'Plum  spaced'; $ws.Range('B4').Value2 = 7; $ws.Range('C4').Value2 = 2
	foreach ($r in 2..4) { $ws.Range("D$r").Formula = "=B$r*C$r" }
	$ws.Range('E2').Value2 = 46000; $ws.Range('E2:E4').NumberFormat = 'yyyy-mm-dd'
	$ws.Range('E3').Value2 = 46001; $ws.Range('E4').Value2 = 46002.5
	$ws.Range('F2').Value2 = $true; $ws.Range('F3').Value2 = $false
	$ws.Range('C2:C4').NumberFormat = '$#,##0.00'
	$ws.Range('D2:D4').NumberFormat = '0.0%'
	$ws.Range('B6').Value2 = 'Sum'; $ws.Range('D6').Formula = '=SUM(D2:D4)'
	$ws.Range('D7').Formula = '=IF(D6>1,"big","small")'
	$ws.Range('D8').Formula = '=Notes!A1*2'
	$ws.Range('D9').Formula = '=VLOOKUP("Pear",A2:C4,3,FALSE)'
	$ws.Range('D10').Formula = '=1/0'
	$ws.Range('A2').Font.Italic = $true; $ws.Range('A2').Font.Underline = 2; $ws.Range('A2').Font.Color = 0x0000FF
	$ws.Range('A3').WrapText = $true
	$ws.Range('B2:B4').HorizontalAlignment = -4108
	$ws.Range('A4:C4').Borders.Item(9).LineStyle = 1
	$ws.Range('A4:C4').Borders.Item(9).Weight = 4
	$ws.Range('A12:C12').Merge(); $ws.Range('A12').Value2 = 'Merged title'
	$ws.Range('A13:A14').Merge(); $ws.Range('A13').Value2 = 'Tall'
	$ws.Columns.Item(1).ColumnWidth = 18
	$ws.Columns.Item(7).Hidden = $true
	$ws.Rows.Item(5).Hidden = $true
	$ws.Rows.Item(3).RowHeight = 30
	$ws.Range('A2').AddComment('Check this') | Out-Null
	$wb.Names.Add('Totals', '=Data!$D$2:$D$4') | Out-Null
	$ws.Range('A2').Select()
	$excel.ActiveWindow.FreezePanes = $false
	$ws.Range('A2').Select()
	$excel.ActiveWindow.FreezePanes = $true
	$two.Range('A1').Value2 = 21
	$two.Range('A2').Value2 = 'x'
	$ws.Activate()
	if (Test-Path $out) { Remove-Item $out }
	$wb.SaveAs($out, 60)
	$wb.Close($false)
} finally {
	$excel.Quit()
	[void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
