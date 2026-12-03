# Records how real Excel formats the value cells of PivotTables whose data fields carry a number
# format, and saves the workbooks as the fixtures excel-pivot-numfmt-*.xlsx. Each also prints the
# cell text and NumberFormat of the report. Run: powershell -File record-xlsx-pivot-number-formats.ps1 [-Out <dir>]
param([string]$Out = "$PSScriptRoot\..\..\..\src\core\xlsx\__fixtures__")
$ErrorActionPreference = 'Stop'
$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
$excel.Visible = $false
$rows = @(@('Region','Product','Amount','Quantity'),@('East','Apple','1234.5','3'),@('East','Pear','99.25','5'),@('West','Apple','500.75','2'),@('West','Pear','20','7'),@('West','Plum','310.5','1'))

function New-Report([string]$name, [scriptblock]$shape) {
  $wb = $excel.Workbooks.Add()
  try {
    $src = $wb.Worksheets.Item(1); $src.Name = 'Data'
    for ($r = 0; $r -lt $rows.Count; $r++) { for ($c = 0; $c -lt 4; $c++) { $src.Cells.Item($r+1,$c+1).Formula = $rows[$r][$c] } }
    $sum = $wb.Worksheets.Add(); $sum.Name = 'Summary'
    $pt = $wb.PivotCaches().Create(1, "Data!R1C1:R6C4").CreatePivotTable("Summary!R3C1", "PT")
    & $shape $pt
    $pt.RefreshTable() | Out-Null
    "== $name  " + $pt.TableRange1.Address()
    foreach ($cell in $pt.TableRange1.Cells) { '{0},{1} text=[{2}] fmt=[{3}]' -f $cell.Row, $cell.Column, $cell.Text, $cell.NumberFormat }
    $wb.SaveAs((Join-Path $Out "excel-pivot-numfmt-$name.xlsx"), 51)
  } finally { $wb.Close($false) }
}

try {
  New-Report 'tabular' {
    param($pt)
    $pt.PivotFields('Region').Orientation = 1
    $pt.PivotFields('Product').Orientation = 1
    $pt.PivotFields('Region').Subtotals(1) = $true
    $pt.AddDataField($pt.PivotFields('Amount'), 'Sum of Amount', -4157).NumberFormat = '"$"#,##0.00'
    $pt.AddDataField($pt.PivotFields('Quantity'), 'Sum of Quantity', -4157).NumberFormat = '0.0'
    $pt.RowAxisLayout(1) | Out-Null
  }
  New-Report 'cross' {
    param($pt)
    $pt.PivotFields('Region').Orientation = 1
    $pt.PivotFields('Product').Orientation = 2
    $pt.AddDataField($pt.PivotFields('Amount'), 'Sum of Amount', -4157).NumberFormat = '0.00%'
  }
  New-Report 'outline-blank' {
    param($pt)
    $pt.PivotFields('Region').Orientation = 1
    $pt.PivotFields('Product').Orientation = 1
    $pt.AddDataField($pt.PivotFields('Amount'), 'Sum of Amount', -4157).NumberFormat = '0.00%'
    $pt.RowAxisLayout(1) | Out-Null
    $pt.PivotFields('Region').LayoutBlankLine = $true
  }
  New-Report 'rows-values' {
    param($pt)
    $pt.PivotFields('Region').Orientation = 1
    $pt.PivotFields('Product').Orientation = 1
    $pt.AddDataField($pt.PivotFields('Amount'), 'Sum of Amount', -4157).NumberFormat = '"$"#,##0.00'
    $pt.AddDataField($pt.PivotFields('Quantity'), 'Sum of Quantity', -4157).NumberFormat = '0.0'
    $pt.DataPivotField.Orientation = 1
    $pt.RowAxisLayout(1) | Out-Null
  }
} finally { $excel.Quit() }
