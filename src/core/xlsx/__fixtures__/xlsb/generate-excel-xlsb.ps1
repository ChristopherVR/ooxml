# Generates excel-features.xlsb (Workbook.SaveAs, xlExcel12 = 50) and the same workbook as
# excel-features.xlsx (xlOpenXMLWorkbook = 51) with real Excel, so the .xlsb reader can be compared
# with the .xlsx reader cell by cell. Covers every cell record (numbers small and large, strings,
# rich text, booleans, errors, formulas of each result type, shared and array formulas), styles and
# number formats, merges, sizes, outlines, defined names, sheet visibility, hyperlinks, notes, panes,
# and a few parts the reader reports instead of loading (conditional formats, validation, a table).
# Run: pwsh -File generate-excel-xlsb.ps1
$ErrorActionPreference = 'Stop'
$xlsb = Join-Path $PSScriptRoot 'excel-features.xlsb'
$xlsx = Join-Path $PSScriptRoot 'excel-features.xlsx'
$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
try {
	$wb = $excel.Workbooks.Add()
	while ($wb.Worksheets.Count -lt 4) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
	$ws = $wb.Worksheets.Item(1); $ws.Name = 'Data'
	$two = $wb.Worksheets.Item(2); $two.Name = 'My Sheet'
	$hidden = $wb.Worksheets.Item(3); $hidden.Name = 'Hidden'
	$very = $wb.Worksheets.Item(4); $very.Name = 'Secret'

	# Values: RK integers and decimals, IEEE doubles, strings, booleans, errors, dates.
	$ws.Range('A1').Value2 = 'Item'; $ws.Range('B1').Value2 = 'Qty'; $ws.Range('C1').Value2 = 'Price'
	$ws.Range('D1').Value2 = 'Total'; $ws.Range('E1').Value2 = 'Date'; $ws.Range('F1').Value2 = 'Done'
	$ws.Range('A2').Value2 = 'Apple'; $ws.Range('B2').Value2 = 3; $ws.Range('C2').Value2 = 1.25
	$ws.Range('A3').Value2 = 'Pear "quoted"'; $ws.Range('B3').Value2 = -5; $ws.Range('C3').Value2 = 0.1
	$ws.Range('A4').Value2 = 'Plum'; $ws.Range('B4').Value2 = 123456789; $ws.Range('C4').Value2 = 3.14159265358979
	$ws.Range('B5').Value2 = 1e300; $ws.Range('C5').Value2 = -0.000123
	$ws.Range('E2').Value2 = 46000; $ws.Range('E3').Value2 = 46001.75
	$ws.Range('E2:E3').NumberFormat = 'yyyy-mm-dd hh:mm'
	$ws.Range('F2').Value2 = $true; $ws.Range('F3').Value2 = $false
	$ws.Range('G2').Formula = '=NA()'; $ws.Range('G2').Copy(); $ws.Range('G2').PasteSpecial(-4163) | Out-Null
	$excel.CutCopyMode = $false
	$ws.Range('A5').Value2 = "Line one`nLine two"; $ws.Range('A5').WrapText = $true

	# Rich text: bold red "Rich", plain " and ", italic blue superscript "runs".
	$ws.Range('A6').Value2 = 'Rich and runs'
	$ws.Range('A6').Characters(1, 4).Font.Bold = $true
	$ws.Range('A6').Characters(1, 4).Font.Color = 0x0000FF
	$ws.Range('A6').Characters(10, 4).Font.Italic = $true
	$ws.Range('A6').Characters(10, 4).Font.Color = 0xFF0000

	# Formulas of every result type, references of every kind.
	foreach ($r in 2..4) { $ws.Range("D$r").Formula = "=B$r*C$r" }
	$ws.Range('D2:D4').FillDown() | Out-Null
	$ws.Range('H2').Formula = '=SUM(D2:D4)'
	$ws.Range('H3').Formula = '=IF(H2>1,"big","small")'
	$ws.Range('H4').Formula = '=''My Sheet''!A1*2'
	$ws.Range('H5').Formula = '=1/0'
	$ws.Range('H6').Formula = '=AND(F2,NOT(F3))'
	$ws.Range('H7').Formula = '=IFERROR(VLOOKUP("Pear*",A2:C4,3,FALSE),-1)'
	$ws.Range('H8').Formula = '=SUMIFS(B2:B4,A2:A4,"<>Apple")'
	$ws.Range('H9').Formula = '=CONCAT(A2,"-",A4)'
	$ws.Range('H10').Formula = '=Totals*2'
	$ws.Range('H10').Formula = '=SUM(Totals)+Rate'
	$ws.Range('H11').Formula = '=-$B$2^2+50%'
	$ws.Range('H12').Formula = '=SUM(B:B)+SUM(2:2)'
	$ws.Range('H13').Formula = '=SUM((B2:B4,C2:C4))'
	$ws.Range('H14').Formula = '=SUM({1,2;3,4})'
	$ws.Range('H15').Formula = '=ROUND(C4, 2)'
	$ws.Range('H16').Formula = '=TEXT(E2,"yyyy")&"!"'
	$ws.Range('H17').Formula = '=Hidden!A1+SUM(Hidden!A1:A3)'
	$ws.Range('H18').Formula = '=A2&" "&A4'
	$ws.Range('H19').Formula = '=ISBLANK(Z1)'
	$ws.Range('I2:I4').FormulaArray = '=B2:B4*2'
	foreach ($r in 2..6) { $ws.Range("J$r").Formula = "=B$r+1" }
	# Functions Excel 2007 numbered (Ftab 369 and up), a newer one stored as a name, array constants.
	$more = @(
		'=EOMONTH(E2,1)', '=NETWORKDAYS(E2,E3)', '=COUNTIFS(B2:B4,">0")', '=AVERAGEIF(B2:B4,">0")',
		'=HEX2DEC("FF")', '=CONVERT(1,"m","ft")', '=WORKDAY(E2,5)', '=ISEVEN(4)',
		'=ROWS({"a",TRUE;#N/A,1.5})', '=AVERAGEIFS(B2:B4,B2:B4,">0")', '=XLOOKUP("Pear*",A2:A4,B2:B4,,2)',
		'=SUM(Data!B2:B4)', '=YEARFRAC(E2,E3)', '=MROUND(7,2)', '=GCD(12,18)', '=EDATE(E2,1)',
		'=WEEKNUM(E2)', '=BIN2DEC("101")', '=IMSUM("1+i","2")', '=SUMPRODUCT(B2:B4,C2:C4)',
		'=CHOOSE(2,"a","b","c")', '=SUM({1,2,3})', '=SUM({1;2})', '=LocalCell'
	)
	for ($i = 0; $i -lt $more.Count; $i++) { $ws.Range("M$($i + 2)").Formula = $more[$i] }

	# Formatting.
	$ws.Range('A1:F1').Font.Bold = $true
	$ws.Range('A1:F1').Interior.Color = 0x00C0FF
	$ws.Range('A2').Font.Italic = $true; $ws.Range('A2').Font.Underline = -4119; $ws.Range('A2').Font.Color = 0x0000FF
	$ws.Range('A3').Font.Strikethrough = $true; $ws.Range('A3').Font.Name = 'Courier New'; $ws.Range('A3').Font.Size = 14
	$ws.Range('A4').Font.Superscript = $true
	$ws.Range('A4').Font.ThemeColor = 5; $ws.Range('A4').Font.TintAndShade = -0.25
	$ws.Range('B2:B4').HorizontalAlignment = -4108
	$ws.Range('B2:B4').VerticalAlignment = -4160
	$ws.Range('C2:C4').NumberFormat = '$#,##0.00'
	$ws.Range('D2:D4').NumberFormat = '0.0%'
	$ws.Range('C5').NumberFormat = '0.00E+00'
	$ws.Range('A7').Value2 = 'Indented'; $ws.Range('A7').IndentLevel = 2
	$ws.Range('A8').Value2 = 'Turned'; $ws.Range('A8').Orientation = 45
	$ws.Range('A9').Value2 = 'Pattern'; $ws.Range('A9').Interior.Pattern = 9; $ws.Range('A9').Interior.PatternColor = 0x008000
	$ws.Range('A10').Value2 = 'Unlocked'; $ws.Range('A10').Locked = $false
	$ws.Range('A11').Value2 = 'Shrink'; $ws.Range('A11').ShrinkToFit = $true
	$ws.Range('B7').Value2 = 'Gradient'; $ws.Range('B7').Interior.Pattern = 4000
	$ws.Range('B7').Interior.Gradient.Degree = 90
	$ws.Range('B7').Interior.Gradient.ColorStops.Clear()
	[void]$ws.Range('B7').Interior.Gradient.ColorStops.Add(0); $ws.Range('B7').Interior.Gradient.ColorStops.Item(1).Color = 0xFFFFFF
	[void]$ws.Range('B7').Interior.Gradient.ColorStops.Add(1); $ws.Range('B7').Interior.Gradient.ColorStops.Item(2).Color = 0xC07000
	$ws.Range('A4:C4').Borders.Item(9).LineStyle = 1; $ws.Range('A4:C4').Borders.Item(9).Weight = 4
	$ws.Range('A4:C4').Borders.Item(8).LineStyle = -4115; $ws.Range('A4:C4').Borders.Item(8).Color = 0x0000FF
	$ws.Range('A4').Borders.Item(7).LineStyle = -4119
	$ws.Range('A4').Borders.Item(5).LineStyle = 1

	# Merges, sizes, outlines.
	$ws.Range('A13:C13').Merge(); $ws.Range('A13').Value2 = 'Merged title'
	$ws.Range('A14:A15').Merge(); $ws.Range('A14').Value2 = 'Tall'
	$ws.Columns.Item(1).ColumnWidth = 18
	$ws.Columns.Item(11).Hidden = $true
	[void]$ws.Columns.Item(12).Group()
	$ws.Rows.Item(12).Hidden = $true
	$ws.Rows.Item(3).RowHeight = 30
	[void]$ws.Rows.Item(16).Group()

	# Names, links, notes, panes, tab colour.
	$wb.Names.Add('Totals', '=Data!$D$2:$D$4') | Out-Null
	$wb.Names.Add('Rate', '=0.2') | Out-Null
	$ws.Names.Add('LocalCell', '=Data!$A$1') | Out-Null
	$hiddenName = $wb.Names.Add('HiddenName', '=Data!$B$2'); $hiddenName.Visible = $false
	$ws.PageSetup.PrintArea = '$A$1:$H$19'
	[void]$ws.Hyperlinks.Add($ws.Range('A18'), 'https://example.com/report', '', 'Open the report', 'Example')
	[void]$ws.Hyperlinks.Add($ws.Range('A19'), '', "'My Sheet'!B2", '', 'Go to My Sheet')
	[void]$ws.Range('A2').AddComment('Check this')
	$ws.Tab.Color = 0x50B000

	# Parts the reader reports rather than loads.
	$cf = $ws.Range('B2:B4').FormatConditions.Add(1, 5, '=2'); $cf.Interior.Color = 0x00FFFF
	$ws.Range('F2:F3').Validation.Add(3, 1, 1, 'TRUE,FALSE') | Out-Null

	# Second sheet: a table, no gridlines, zoom.
	$two.Range('A1').Value2 = 21
	$two.Range('A2').Value2 = 'x'
	$two.Range('C1').Value2 = 'Name'; $two.Range('D1').Value2 = 'Value'
	$two.Range('C2').Value2 = 'a'; $two.Range('D2').Value2 = 1
	$two.Range('C3').Value2 = 'b'; $two.Range('D3').Value2 = 2
	$table = $two.ListObjects.Add(1, $two.Range('C1:D3'), [Type]::Missing, 1); $table.Name = 'Prices'
	$two.Range('G5').Formula = '=SUM(Prices[Value])'
	$two.PageSetup.Orientation = 2
	$two.PageSetup.CenterHeader = 'Report'
	[void]$two.Range('A1:A2').AutoFilter(1)
	$two.Activate(); $excel.ActiveWindow.DisplayGridlines = $false; $excel.ActiveWindow.Zoom = 85
	$hidden.Range('A1').Value2 = 7; $hidden.Range('A2').Value2 = 8; $hidden.Range('A3').Value2 = 9
	$hidden.Protect('pw')
	$very.Range('A1').Value2 = 'very hidden'

	$ws.Activate()
	[void]$ws.Range('B3').Select()
	$excel.ActiveWindow.FreezePanes = $true
	$excel.ActiveWindow.Zoom = 110
	$hidden.Visible = 0
	$very.Visible = 2
	$wb.Protect('pw', $true)
	foreach ($file in @($xlsb, $xlsx)) { if (Test-Path $file) { Remove-Item $file } }
	$wb.SaveAs($xlsb, 50)
	$wb.SaveAs($xlsx, 51)
	$wb.Close($false)
} finally {
	$excel.Quit()
	[void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
