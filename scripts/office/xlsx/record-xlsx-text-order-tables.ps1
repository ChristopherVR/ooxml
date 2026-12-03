# Records the order native Excel gives single characters and hyphen/apostrophe positions, as the
# matrix of `<` over every pair (a formula comparison, which Data > Sort and SORT() agree with, see
# record-xlsx-text-order-formulas.ps1), and whether a character is ignored between two letters.
# Own hidden Excel instance. Output: lists with their item texts and less-than matrices.
param([string]$OutputFile = (Join-Path $env:TEMP 'xlsx-text-order-tables-native.json'))
$ErrorActionPreference = 'Stop'
function Chars([int[]]$ranges) {
    $out = @()
    for ($i = 0; $i -lt $ranges.Count; $i += 2) { for ($c = $ranges[$i]; $c -le $ranges[$i + 1]; $c++) { $out += [string][char]$c } }
    $out
}
$lists = [ordered]@{}
$lists['ignorable'] = @('ab','-ab','a-b','ab-','''ab','a''b','ab''','a--b','a-''b','a''-b','--ab','ab--','a-b-','-a-b','-ab-','a-b-c','a-bc','ab-c','abc-','-abc','a b','ab ','a.b','a_b','a,b','a/b','a~b','b-a','b-','-b','a','b','ab','abc','a-','-a','a''','''a')
$ascii = (Chars @(0x21,0x2F,0x3A,0x40,0x5B,0x60,0x7B,0x7E)) | Where-Object { $_ -ne "'" }
$lists['symbols'] = @(' ') + $ascii + (Chars @(0xA1,0xBF,0xD7,0xD7,0xF7,0xF7,0x2010,0x2027,0x2030,0x205E,0x20A0,0x20BF,0x2100,0x2122,0x2190,0x21FF,0x2200,0x22FF,0x25A0,0x25FF,0x2600,0x2610,0x3001,0x3011,0xFF01,0xFF0F,0xFF1A,0xFF20,0xFF3B,0xFF40,0xFF5B,0xFF65)) + @('0','1','9','a','z','A')
$marks = @(); foreach ($c in (Chars @(0x300,0x36F))) { $marks += ('e' + $c) }
$lists['marks'] = @('e','E') + $marks
$latin = (Chars @(0x61,0x7A)) + (Chars @(0xf8,0xf8,0x111,0x111,0x142,0x142,0xfe,0xfe,0xf0,0xf0,0x133,0x133,0x14b,0x14b,0x192,0x192,0x138,0x138,0x149,0x149,0xdf,0xdf,0xe6,0xe6,0x153,0x153,0x131,0x131,0x130,0x130,0x1c6,0x1c6,0x1c8,0x1c8,0x237,0x237))
$lists['letters'] = $latin + (Chars @(0x391,0x3A9,0x3B1,0x3C9,0x410,0x44F,0x5D0,0x5D5,0x627,0x62C,0x3041,0x3055,0x30A1,0x30B0,0xFF66,0xFF80,0xFF21,0xFF25,0xFF41,0xFF45,0xFF10,0xFF13,0x2460,0x2463,0xB9,0xB9,0xB2,0xB3,0xBD,0xBD,0x2160,0x2163,0x4E00,0x4E03,0xAC00,0xAC03,0x1100,0x1102,0x0E01,0x0E03)) + @('1','2','a','A')
$dashes = @(0x2D,0x2010,0x2011,0x2012,0x2013,0x2014,0x2015,0x2212,0x27,0x2019,0x2018,0xB7,0x20,0x5F,0xAD,0xFF0D,0xFF07,0x2E,0x60,0xB4) | ForEach-Object { "a" + [string][char]$_ + "b" }
$lists["dashes"] = @("ab","aab","aaab","bab","acb") + $dashes + @("a-b","a-c")
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$result = [ordered]@{}
try {
    $wb = $excel.Workbooks.Add(); $ws = $wb.Sheets.Item(1)
    foreach ($name in $lists.Keys) {
        $items = @($lists[$name] | Select-Object -Unique)
        $n = $items.Count
        $ws.Cells.Clear() | Out-Null
        $ws.Range("A1:A$n").NumberFormat = '@'
        for ($i = 0; $i -lt $n; $i++) { $ws.Cells.Item($i + 1, 1).Value2 = [string]$items[$i] }
        $ws.Range('C1').Formula2 = "=--(A1:A$n<TRANSPOSE(A1:A$n))"
        $ws.Range('B1').Formula2 = ('=--(("a"&A1:A' + $n + '&"b")="ab")')
        $excel.Calculate()
        $less = $ws.Range($ws.Cells.Item(1, 3), $ws.Cells.Item($n, 2 + $n)).Value2
        $rows = @(); for ($r = 1; $r -le $n; $r++) { $line = New-Object System.Text.StringBuilder; for ($c = 1; $c -le $n; $c++) { $v = [int]$less[$r, $c]; [void]$line.Append($v) }; $rows += $line.ToString() }
        $ign = @(); for ($r = 1; $r -le $n; $r++) { $ign += [int]$ws.Cells.Item($r, 2).Value2 }
        $result[$name] = [ordered]@{ items = $items; less = $rows; ignoredBetweenLetters = $ign }
        Write-Host "$name $n"
    }
    $wb.Close($false)
} finally { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
$result | ConvertTo-Json -Depth 6 -Compress | Set-Content -Path $OutputFile -Encoding UTF8
