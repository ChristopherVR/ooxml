# Generates the native XLSB/XLSX twins for the inline list prompts and alerts test.
# Requires desktop Excel; only the new fixture workbook is opened.
$ErrorActionPreference = 'Stop'
$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
$workbook = $null
try {
    $workbook = $excel.Workbooks.Add()
    $workbook.BuiltinDocumentProperties.Item('Author').Value = 'Alice'
    $sheet = $workbook.Worksheets.Item(1)
    $sheet.Cells.Item(2, 2) = 'Red'
    foreach ($style in 1..3) {
        $row = $style + 1
        $rule = $sheet.Range("B$row").Validation
        $rule.Add(3, $style, 1, 'Red,Green,Blue')
        $rule.InputTitle = "Pick color $style"
        $rule.InputMessage = 'Choose <red> or green & blue'
        $rule.ErrorTitle = "Invalid $style"
        $rule.ErrorMessage = 'Select from the list.'
        $rule.ShowInput = ($style -ne 2)
        $rule.ShowError = ($style -ne 3)
        $rule.IgnoreBlank = $true
        $rule.InCellDropdown = ($style -ne 2)
    }
    $workbook.SaveAs((Join-Path $PSScriptRoot 'excel-list-messages.xlsb'), 50)
    $workbook.SaveAs((Join-Path $PSScriptRoot 'excel-list-messages.xlsx'), 51)
} finally {
    if ($workbook) { $workbook.Close($false) }
    $excel.Quit()
}
