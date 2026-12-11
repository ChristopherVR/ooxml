# Requires desktop Excel. Creates the XLSB and XLSX twins for absolute list-source validation.
$ErrorActionPreference = 'Stop'
$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
$workbook = $null
try {
    $workbook = $excel.Workbooks.Add()
    $sheet = $workbook.Worksheets.Item(1)
    $sheet.Range('D2').Value2 = 'Red'
    $sheet.Range('D3').Value2 = 'Green'
    $sheet.Range('D4').Value2 = 'Blue'
    $sheet.Range('B2').Value2 = 'Green'
    $sheet.Range('E5').Value2 = 'Orange'
    $sheet.Range('F5').Value2 = 'Purple'
    $sheet.Range('G5').Value2 = 'Yellow'

    $rule = $sheet.Range('B2:B3').Validation
    $rule.Add(3, 2, 1, '=$D$2:$D$4')
    $rule.InputTitle = 'Palette'
    $rule.InputMessage = 'Pick from cells D2:D4.'
    $rule.ShowInput = $true
    $rule.ShowError = $true
    $rule.IgnoreBlank = $false
    $rule.InCellDropdown = $true

    $rule = $sheet.Range('C2').Validation
    $rule.Add(3, 1, 1, '=$D$2')
    $rule.ShowInput = $true
    $rule.ShowError = $true
    $rule.IgnoreBlank = $true
    $rule.InCellDropdown = $false

    $rule = $sheet.Range('C3').Validation
    $rule.Add(3, 3, 1, '=$E$5:$G$5')
    $rule.ShowError = $true
    $rule.InCellDropdown = $true

    $workbook.SaveAs((Join-Path $PSScriptRoot 'excel-list-range.xlsb'), 50)
    $workbook.SaveAs((Join-Path $PSScriptRoot 'excel-list-range.xlsx'), 51)
} finally {
    if ($workbook) { $workbook.Close($false) }
    $excel.Quit()
}
