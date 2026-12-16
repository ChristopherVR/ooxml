# Records XIRR results from a new, hidden native Excel instance: leading zero or blank entries,
# starting guesses, multiple roots, multi-area and large references.
# Intentional test fixture generation; it never attaches to a user's workbook.
param([string]$OutputFile = (Join-Path $env:TEMP 'xlsx-xirr-native.json'))
$ErrorActionPreference = 'Stop'
# Worksheet inputs, by address (blank cells are left out).
$cells = [ordered]@{
    # Leading blank cash flow with a date, then a blank date too.
    A2 = -100; A3 = 120; B1 = 39000; B2 = 40000; B3 = 40365
    C2 = -100; C3 = 120; D2 = 40000; D3 = 40365
    # Leading zero cash flow decades before the first payment.
    E1 = 0; E2 = -100; E3 = 120; F1 = 30000; F2 = 40000; F3 = 40365
    # Two areas with a gap between them.
    G1 = -100; G2 = 50; G4 = 40; G5 = 30; H1 = 40000; H2 = 40200; H4 = 40400; H5 = 40600
    # A tall sparse schedule.
    I1 = -1000; I3 = 300; I5000 = 900; J1 = 40000; J3 = 40100; J5000 = 40800
    # Leading blank cash flows before a blank-dated run.
    K3 = -100; K4 = 60; K5 = 70; L1 = 39500; L2 = 39600; L3 = 40000; L4 = 40365; L5 = 40730
}
$formulas = @(
    '=XIRR(A1:A3,B1:B3)', '=XIRR(C1:C3,D1:D3)', '=XIRR(E1:E3,F1:F3)', '=XIRR(K1:K5,L1:L5)',
    '=XIRR(A2:A3,B2:B3)', '=XIRR((G1:G2,G4:G5),(H1:H2,H4:H5))', '=XIRR(G1:G5,H1:H5)',
    '=XIRR((G1:G2,G4:G5),H1:H4)', '=XIRR(G1:G4,(H1:H2,H4:H5))',
    '=XIRR(I1:I10000,J1:J10000)', '=XIRR(I:I,J:J)', '=XIRR(I1:I5000,J1:J5000,-0.5)',
    '=XIRR(I1:I5000,J1:J5000,5)'
)
$schedules = @(
    @('{0,-100,120}', '{39000,40000,40365}'),
    @('{0,-100,120}', '{30000,40000,40365}'),
    @('{0,-100,120}', '{1,40000,40365}'),
    @('{0,0,-100,120}', '{20000,30000,40000,40365}'),
    @('{0,-100,0,120}', '{39000,40000,40100,40365}'),
    @('{-100,120}', '{40000,40365}'),
    @('{-100,230,-132}', '{40000,40365,40730}'),
    @('{-1000,100,100,100,100,1100}', '{40000,40365,40730,41095,41460,41825}'),
    @('{-100,10,10,10,10,10}', '{40000,40365,40730,41095,41460,41825}'),
    @('{-100,1000}', '{40000,40001}'),
    @('{-100,101}', '{40000,76500}'),
    @('{100,-50,-60}', '{40000,40365,40730}'),
    @('{0,100,-50,-60}', '{30000,40000,40365,40730}')
)
foreach ($pair in $schedules) {
    $formulas += "=XIRR($($pair[0]),$($pair[1]))"
    foreach ($guess in @(-0.99, -0.9, -0.5, 0, 0.05, 0.15, 0.25, 0.5, 1, 2, 5, 10, 100, 1000)) {
        $formulas += "=XIRR($($pair[0]),$($pair[1]),$guess)"
    }
}
foreach ($guess in @(-0.9, 0, 0.5, 5, 100)) {
    $formulas += "=XIRR(A1:A3,B1:B3,$guess)"
    $formulas += "=XIRR(C1:C3,D1:D3,$guess)"
    $formulas += "=XIRR(E1:E3,F1:F3,$guess)"
    $formulas += "=XIRR(K1:K5,L1:L5,$guess)"
}
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $workbook = $excel.Workbooks.Add()
    $sheet = $workbook.Sheets.Item(1)
    foreach ($address in $cells.Keys) { $sheet.Range($address).Value2 = $cells[$address] }
    $sheet.Columns('Z').ColumnWidth = 120
    $cell = $sheet.Range('Z1')
    $results = @()
    foreach ($formula in ($formulas | Select-Object -Unique)) {
        $cell.Formula2 = $formula
        $excel.Calculate()
        $isError = $sheet.Evaluate('ISERROR(Z1)')
        $value = if ($isError) { [string]$cell.Text } else { $cell.Value2 }
        $results += @{ formula = $formula; value = $value; type = $(if ($isError) { 'error' } else { 'number' }) }
    }
    @{ version = $excel.Version; cells = $cells; cases = $results } | ConvertTo-Json -Depth 5 |
        Set-Content -LiteralPath $OutputFile -Encoding utf8
    Write-Output ('Excel ' + $excel.Version + ': ' + $results.Count + ' cases recorded to ' + $OutputFile)
} finally {
    if ($null -ne $workbook) { $workbook.Close($false) }
    $excel.Quit()
}
