# Records how real Excel formats the value cells of a PivotTable whose data fields carry a number format.
# Run: powershell -File record-xlsx-pivot-number-formats.ps1 -Out <dir>
param([string]$Out = "$PSScriptRoot\..\..\..\src\core\xlsx\__fixtures__")
$ErrorActionPreference = 'Stop'
$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
$excel.Visible = $false
try {
  $wb = $excel.Workbooks.Add()
  $src = $wb.Worksheets.Item(1); $src.Name = 'Data'
  $rows = @(@('Region','Product','Amount','Quantity'),@('East','Apple',1234.5,3),@('East','Pear',99.25,5),@('West','Apple',500.75,2),@('West','Pear',20,7),@('West','Plum',310.5,1))
  for ($r = 0; $r -lt $rows.Count; $r++) { for ($c = 0; $c -lt 4; $c++) { $src.Cells.Item($r+1,$c+1).Formula = [string]$rows[$r][$c] } }
  $sum = $wb.Worksheets.Add(); $sum.Name = 'Summary'
  $cache = $wb.PivotCaches().Create(1, "Data!R1C1:R6C4")
  $pt = $cache.CreatePivotTable("Summary!R3C1", "PT")
  $pt.PivotFields('Region').Orientation = 1
  $pt.PivotFields('Product').Orientation = 1
  $pt.PivotFields('Product').Position = 2
  $pt.PivotFields('Region').Subtotals(1) = $true
  $d1 = $pt.AddDataField($pt.PivotFields('Amount'), 'Sum of Amount', -4157)
  $d1.NumberFormat = '"$"#,##0.00'
  $d2 = $pt.AddDataField($pt.PivotFields('Quantity'), 'Sum of Quantity', -4157)
  $d2.NumberFormat = '0.0'
  $pt.TableStyle2 = 'PivotStyleLight16'
  $pt.RowAxisLayout(1) | Out-Null  # tabular
  $pt.RefreshTable() | Out-Null
  $range = $pt.TableRange1
  "TableRange1 " + $range.Address()
  foreach ($cell in $range.Cells) { '{0},{1} text=[{2}] fmt=[{3}] val=[{4}]' -f $cell.Row, $cell.Column, $cell.Text, $cell.NumberFormat, $cell.Value2 }
  "Blank cell beyond: " + $sum.Cells.Item(2,1).NumberFormat
  $path = Join-Path $Out 'excel-pivot-number-formats.xlsx'
  $wb.SaveAs($path, 51)
  $wb.Close($false)
  "saved $path"
} finally { $excel.Quit() }
