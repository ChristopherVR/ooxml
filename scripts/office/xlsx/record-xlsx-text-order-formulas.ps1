# Records how native Excel's formulas order the texts of record-xlsx-text-sort.ps1: SORT() and the
# matrix of `<` and `=` over every pair, to compare with Data > Sort. Own hidden Excel instance.
param(
    [string]$SortRecording = (Join-Path $env:TEMP 'xlsx-text-sort-native.json'),
    [string]$OutputFile = (Join-Path $env:TEMP 'xlsx-text-order-formulas-native.json')
)
$ErrorActionPreference = 'Stop'
$recorded = (Get-Content -Raw -Path $SortRecording -Encoding UTF8) | ConvertFrom-Json
$inp = @($recorded.input)
$n = $inp.Count
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$result = [ordered]@{ input = $inp }
try {
    $wb = $excel.Workbooks.Add(); $ws = $wb.Sheets.Item(1)
    $ws.Range("A1:A$($n + 1)").NumberFormat = '@'
    for ($i = 0; $i -lt $n; $i++) { $ws.Cells.Item($i + 1, 1).Value2 = [string]$inp[$i] }
    $ws.Range('C1').Formula2 = "=SORT(A1:A$n)"
    $excel.Calculate()
    $sorted = @(); for ($i = 1; $i -le $n; $i++) { $sorted += [string]$ws.Cells.Item($i, 3).Value2 }
    $result['sortFunction'] = $sorted
    $ws.Range('E1').Formula2 = "=--(A1:A$n<TRANSPOSE(A1:A$n))"
    $excel.Calculate()
    $less = $ws.Range($ws.Cells.Item(1, 5), $ws.Cells.Item($n, 4 + $n)).Value2
    $rows = @(); for ($r = 1; $r -le $n; $r++) { $line = ''; for ($c = 1; $c -le $n; $c++) { $line += [string][int]$less[$r, $c] }; $rows += $line }
    $result['lessMatrix'] = $rows   # rows[i][j] = 1 when input[i] < input[j]
    $wb.Close($false)
} finally { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
$result | ConvertTo-Json -Depth 6 | Set-Content -Path $OutputFile -Encoding UTF8
