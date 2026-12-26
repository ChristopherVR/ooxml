# Records again the XIRR results of `excel-xirr-search.json` (its formulas are the input) from a new,
# hidden native Excel instance. The low digits of a rate show which bracket Excel halved to reach it.
# Intentional test fixture generation; it never attaches to a user's workbook.
param(
    [string]$InputFile = (Join-Path $PSScriptRoot '../../../src/core/xlsx/formula/__fixtures__/excel-xirr-search.json'),
    [string]$OutputFile = (Join-Path $env:TEMP 'xlsx-xirr-search-native.json')
)
$ErrorActionPreference = 'Stop'
$formulas = (Get-Content -LiteralPath $InputFile -Raw | ConvertFrom-Json).cases | ForEach-Object { $_[0] }
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $workbook = $excel.Workbooks.Add()
    $sheet = $workbook.Sheets.Item(1)
    $cell = $sheet.Range('Z1')
    $rows = foreach ($formula in $formulas) {
        $cell.Formula2 = $formula
        $value = if ($sheet.Evaluate('ISERROR(Z1)')) { [string]$cell.Text } else { $cell.Value2 }
        "`t`t" + (ConvertTo-Json -Compress -InputObject @($formula, $value))
    }
    $build = "$($excel.Version).$($excel.Build)"
    "{`n`t`"build`": `"$build`",`n`t`"cases`": [`n$($rows -join ",`n")`n`t]`n}" |
        Set-Content -LiteralPath $OutputFile -Encoding utf8
    Write-Output "Excel ${build}: $($rows.Count) cases recorded to $OutputFile"
} finally {
    if ($null -ne $workbook) { $workbook.Close($false) }
    $excel.Quit()
}
