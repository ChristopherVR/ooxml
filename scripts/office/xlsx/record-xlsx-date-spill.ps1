# Records how native Excel evaluates Analysis ToolPak date functions given ranges / spill ranges,
# through Range.Formula2 (dynamic array aware) and Range.Formula (implicit intersection), and saves
# the workbook so the saved XML (cm / t="array" flags) can be inspected.
# Intentional test fixture generation; it uses its own hidden Excel instance.
param(
    [string]$OutputFile = (Join-Path $env:TEMP 'xlsx-date-spill-native.json'),
    [string]$SaveFile = (Join-Path $env:TEMP 'xlsx-date-spill-native.xlsx')
)
$ErrorActionPreference = 'Stop'
$exprs = @(
    'EDATE(A2#,1)', 'EDATE(A2:A4,1)', 'EDATE(A2:A4,{1;2;3})', 'EDATE(A2#,B2#)', 'EDATE(5,A2#)',
    'EOMONTH(A2#,1)', 'EOMONTH(A2:A4,1)', 'EDATE({44927;44958;44986},1)',
    'EDATE(SEQUENCE(3,1,44927,31),1)', 'EDATE(A2,1)', 'EDATE(A2:A4,1)+0', 'SUM(EDATE(A2#,1))',
    'WORKDAY(A2#,5)', 'WORKDAY(A2:A4,5)', 'NETWORKDAYS(A2#,A2#+10)', 'NETWORKDAYS(A2:A4,A2:A4+10)',
    'YEARFRAC(A2#,A2#+100)', 'YEARFRAC(A2:A4,A2:A4+100)', 'DATEDIF(A2#,A2#+100,"d")',
    'WORKDAY.INTL(A2#,5)', 'NETWORKDAYS.INTL(A2#,A2#+10)', 'DAYS(A2#+10,A2#)', 'DAYS360(A2#,A2#+100)',
    'DAY(A2#)', 'MONTH(A2#)', 'WEEKDAY(A2#)', 'WEEKNUM(A2#)', 'ISOWEEKNUM(A2#)', 'DATE(2023,A2#,1)',
    'DATEVALUE(C2#)', 'TIME(A2#,0,0)', 'HOUR(A2#)', 'DAYS(A2#,1)', 'EDATE(A2#,1)*1',
    'ROUND(EDATE(A2#,1),0)', 'SUM(EOMONTH(A2#,0))', 'IF(TRUE,EDATE(A2#,1))', 'EDATE(INDEX(A2#,0),1)',
    'MAP(A2#,LAMBDA(x,EDATE(x,1)))', 'BYROW(A2#,LAMBDA(x,EDATE(x,1)))', 'EDATE(TAKE(A2#,2),1)',
    'COUPNUM(A2#+100,A2#+1000,2)', 'PRICEDISC(A2#,A2#+200,5%,100)', 'YEARFRAC(A2#,A2)',
    'EDATE(@A2#,1)', 'EDATE(A2#+0,1)', 'EDATE(--A2#,1)', 'EDATE(INDEX(A2:A4,{1;2;3}),1)', 'EOMONTH(A2#+0,1)', 'WORKDAY(A2#+0,5)', 'WORKDAY(SEQUENCE(3,1,44927,31),5)', 'NETWORKDAYS(SEQUENCE(3,1,44927,31),45100)', 'EOMONTH(SEQUENCE(3,1,44927,31),1)', 'EDATE(A2,A2#)', 'EDATE(A2:A4,A2:A4)', 'EOMONTH(A2:A4,A2:A4)'
)
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$rows = @()
try {
    $wb = $excel.Workbooks.Add()
    $ws = $wb.Sheets.Item(1)
    $ws.Range('A2').Formula2 = '=SEQUENCE(3,1,44927,31)'
    $ws.Range('B2').Formula2 = '=SEQUENCE(3,1,1,1)'
    $ws.Range('C2').Formula2 = '=TEXT(SEQUENCE(3,1,44927,31),"yyyy-mm-dd")'
    $col = 4
    foreach ($place in @(2, 3, 10)) {
        foreach ($mode in @('Formula2', 'Formula')) {
            foreach ($e in $exprs) {
                $col++
                $cell = $ws.Cells.Item($place, $col)
                try {
                    if ($mode -eq 'Formula2') { $cell.Formula2 = "=$e" } else { $cell.Formula = "=$e" }
                } catch { $rows += [ordered]@{ row = $place; mode = $mode; formula = $e; error = $_.Exception.Message }; continue }
                $excel.Calculate()
                $rng = $ws.Range($ws.Cells.Item($place, $col), $ws.Cells.Item($place + 3, $col))
                $vals = @(); foreach ($c in $rng.Cells) { $vals += $c.Text }
                $rows += [ordered]@{
                    row = $place; mode = $mode; formula = $e; stored = [string]$cell.Formula2
                    hasSpill = [bool]$cell.HasSpill; hasArray = [bool]$cell.HasArray; values = $vals
                }
            }
        }
    }
    $wb.SaveAs($SaveFile, 51)
    $wb.Close($false)
} finally { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
$rows | ConvertTo-Json -Depth 6 | Set-Content -Path $OutputFile -Encoding UTF8
