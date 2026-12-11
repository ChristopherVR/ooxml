# Records native ACOT/ACOTH results (including very small angles) in Excel's cached cells.
# Run on Windows with desktop Excel. The new temporary workbook is always closed.
$ErrorActionPreference = 'Stop'
$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
$workbook = $null
try {
    $workbook = $excel.Workbooks.Add()
    $sheet = $workbook.Worksheets.Item(1)
    $args0 = @(
        '0'
        '-0'
        '1'
        '-1'
        '2'
        '-2'
        '1.00000000000001'
        '1.0000000001'
        '1.001'
        '-1.00000000000001'
        '-1.0000000001'
        '-1.001'
        '1+2^-52'
        '-1-2^-52'
        '1E-307'
        '-1E-300'
        '1E8'
        '-1E8'
        '1E16'
        '1E20'
        '-1E20'
        '1E100'
        '-1E100'
        '1E300'
        '2E307'
        '4E307'
        '5E307'
        '-5E307'
        '9.9E307'
        '-9.9E307'
        '"bad"'
    )
    $i = 1
    foreach ($func in @('ACOT', 'ACOTH')) {
        foreach ($argument in $args0) {
            $sheet.Cells.Item($i, 1).Formula = "=$func($argument)"
            $i++
        }
    }
    $excel.Calculate()
    $workbook.SaveAs((Join-Path $PSScriptRoot 'acot-precision.xlsx'), 51)
} finally {
    if ($workbook) { $workbook.Close($false) }
    $excel.Quit()
}
