# Finds the deepest LAMBDA recursion native Excel evaluates, by bisection over the depth, for a
# plain recursion (1+f(n-1)), a tail call (f(n-1)) and a two-argument accumulator.
# Intentional test fixture generation; it uses its own hidden Excel instance.
param([string]$OutputFile = (Join-Path $env:TEMP 'xlsx-lambda-recursion-native.json'))
$ErrorActionPreference = 'Stop'
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$shapes = [ordered]@{
    plain = 'LET(f,LAMBDA(f,n,IF(n=0,0,1+f(f,n-1))),f(f,{0}))'
    tail = 'LET(f,LAMBDA(f,n,IF(n=0,0,f(f,n-1))),f(f,{0}))'
    accumulator = 'LET(f,LAMBDA(f,n,a,IF(n=0,a,f(f,n-1,a+1))),f(f,{0},0))'
    named = 'LET(g,LAMBDA(g,n,IF(n<=1,1,n*0+g(g,n-1))),g(g,{0}))'
}
$result = [ordered]@{}
try {
    $wb = $excel.Workbooks.Add(); $ws = $wb.Sheets.Item(1)
    foreach ($name in $shapes.Keys) {
        $probe = {
            param($n)
            $ws.Range('A1').Formula2 = '=' + ($shapes[$name] -replace '\{0\}', $n)
            $excel.Calculate()
            [string]$ws.Range('A1').Text
        }
        $lo = 1; $hi = 200000   # lo works, hi (assumed) fails
        if ((& $probe $hi) -notmatch '^#') { $result[$name] = [ordered]@{ maxDepth = $hi; note = 'no limit below hi' }; continue }
        while ($hi - $lo -gt 1) {
            $mid = [int](($lo + $hi) / 2)
            if ((& $probe $mid) -match '^#') { $hi = $mid } else { $lo = $mid }
        }
        $result[$name] = [ordered]@{ maxDepth = $lo; firstError = $hi; errorText = (& $probe $hi); okValue = (& $probe $lo) }
    }
    $wb.Close($false)
} finally { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
$result | ConvertTo-Json -Depth 5 | Set-Content -Path $OutputFile -Encoding UTF8
