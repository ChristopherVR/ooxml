# Records which texts native Excel treats as equal for `=`, COUNTIF, MATCH and XMATCH (as opposed to
# the order `<` gives), for forms the order puts together: circled, superscript, subscript, full-width,
# ligatures, accents, case. Also YEARFRAC basis, WEEKNUM and WORKDAY.INTL weekend given a range.
# Own hidden Excel instance. Output: JSON list of {formula, text}.
param([string]$OutputFile = (Join-Path $env:TEMP 'xlsx-text-equality-native.json'))
$ErrorActionPreference = 'Stop'
function U([int[]]$codes) { -join ($codes | ForEach-Object { [char]$_ }) }
$pairs = @(
    @((U 0x2460), (U 0xB9)), @((U 0xB9), '1'), @((U 0x2460), '1'), @((U 0xB2), '2'), @((U 0x2082), '2'), @((U 0xB2), (U 0x2082)),
    @((U 0xFF11), '1'), @((U 0xFF21), 'A'), @((U 0xAA), 'a'), @((U 0xBA), 'o'), @((U 0xFB01), 'fi'), @((U 0xDF), 'ss'),
    @((U 0xE9), 'e'), @((U 0x3C3), (U 0x3C2)), @('A', 'a'), @((U 0xBD), '1'), @((U 0x2160), 'I'), @((U 0x2102), 'C'),
    @((U 0x2122), 'TM'), @((U 0x131), 'i'), @((U 0xFF71), (U 0x30A2)), @((U 0x30A2), (U 0x3042)), @((U 0xAD), ''), @('co-op', 'coop'), @((U 0xA0), ' ')
)
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$rows = @()
try {
    $wb = $excel.Workbooks.Add(); $ws = $wb.Sheets.Item(1)
    foreach ($p in $pairs) {
        $ws.Range('A1').NumberFormat = '@'; $ws.Range('B1').NumberFormat = '@'
        $ws.Range('A1').Value2 = [string]$p[0]; $ws.Range('B1').Value2 = [string]$p[1]
        $ws.Range('C1').Formula2 = '=A1=B1'
        $ws.Range('D1').Formula2 = '=COUNTIF(A1,B1)'
        $ws.Range('E1').Formula2 = '=IFERROR(MATCH(A1,B1:B1,0),0)'
        $ws.Range('F1').Formula2 = '=IFERROR(XMATCH(A1,B1:B1,0),0)'
        $ws.Range('G1').Formula2 = '=ROWS(UNIQUE(A1:B1,TRUE))'
        $excel.Calculate()
        $rows += [ordered]@{ a = [string]$p[0]; b = [string]$p[1]; equal = [bool]$ws.Range('C1').Value2; countif = [int]$ws.Range('D1').Value2; match = [int]$ws.Range('E1').Value2; xmatch = [int]$ws.Range('F1').Value2; uniqueCols = [int]$ws.Range('G1').Value2 }
    }
    # Range arguments: YEARFRAC basis, WEEKNUM return type, WORKDAY.INTL weekend, EDATE over a union and an intersection
    $ws.Range('A5').Value2 = 44927; $ws.Range('A6').Value2 = 1; $ws.Range('A7').Value2 = 2
    $ws.Range('B5').Value2 = 45000
    $exprs = @('YEARFRAC(A5,B5,A6:A7)', 'WEEKNUM(A5,A6:A7)', 'WORKDAY.INTL(A5,1,A6:A7)', 'EDATE(A5:A7 A5:B5,1)', 'EDATE((A5,B5),1)', 'EDATE(A5:INDEX(A5:A7,2),1)', 'EDATE(A5:INDEX(A5:A7,1),1)')
    foreach ($e in $exprs) {
        $ws.Range('J1').Formula2 = "=$e"; $excel.Calculate()
        $rows += [ordered]@{ formula = $e; text = @(1..3 | ForEach-Object { [string]$ws.Cells.Item($_, 10).Text }) }
        $ws.Range('J1:J5').Clear() | Out-Null
    }
    $wb.Close($false)
} finally { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
$rows | ConvertTo-Json -Depth 5 | Set-Content -Path $OutputFile -Encoding UTF8
