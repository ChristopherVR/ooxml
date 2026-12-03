# Records how native Excel orders and finds text: Range.Sort (ascending, descending, case
# sensitive) over a list that exercises accents, case, punctuation, hyphens and apostrophes, digits
# in text, symbols, full and half width, ligatures and blanks, and Range.Find (part and whole, with
# and without MatchCase) for match rules. Intentional test fixture generation; own hidden Excel.
param([string]$OutputFile = (Join-Path $env:TEMP 'xlsx-text-sort-native.json'))
$ErrorActionPreference = 'Stop'
function U([int[]]$codes) { -join ($codes | ForEach-Object { [char]$_ }) }
$items = @(
    'a','A','b','B','e','E',(U 0xE9),(U 0xC9),(U 0xE8),'f','z',(U 0xE4),(U 0xF6),'o','n',(U 0xF1),'ab','AB','Ab','aB',
    'coop','co-op','co op',"co'op",'co.op','co_op','a-b','ab','a b','a_b','a.b',"a'b",'-a',"'a",'a-','a''',
    'a1','a10','a2','10a','2a','1','10','2','1a','a 1','a1b','a01','007','7',
    '!','"','#','$','%','&','(',')','*','+',',','-','.','/',':',';','<','=','>','?','@','[','\',']','^','_','`','{','|','}','~',' ',
    (U 0xFF41),(U 0xFF21),(U 0xFF71),(U 0x30A2),(U 0x3042),(U 0xFF11),
    (U 0xDF),'ss','SS',(U 0xE6),'ae',(U 0x153),'oe',(U 0xFB01),'fi','fl',(U 0xFB02),
    (U 0x3C3),(U 0x3C2),(U 0x3A3),(U 0x131),'i','I',(U 0x130),
    'The','the','Resume',('R'+(U 0xE9)+'sum'+(U 0xE9)),('Re'+(U 0x301)+'sume'),'resume',
    ('cote'),('cot'+(U 0xE9)),('c'+(U 0xF4)+'te'),('c'+(U 0xF4)+'t'+(U 0xE9)),
    'Z',(U 0x20AC),(U 0xA3),(U 0xA9),(U 0xB0),(U 0xB1),(U 0x2013),(U 0x2014),(U 0x2018),(U 0x2019),(U 0x4E2D),(U 0x4E00),(U 0x41F),(U 0x430)
)
# deterministic shuffle
$rng = 12345
$order = 0..($items.Count - 1)
for ($i = $order.Count - 1; $i -gt 0; $i--) {
    $rng = ($rng * 1103515245 + 12345) % 2147483648
    $j = $rng % ($i + 1)
    $t = $order[$i]; $order[$i] = $order[$j]; $order[$j] = $t
}
$inp = @($order | ForEach-Object { $items[$_] })
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$result = [ordered]@{ input = $inp }
try {
    $wb = $excel.Workbooks.Add(); $ws = $wb.Sheets.Item(1)
    $n = $inp.Count
    function Load-Items($ws, $list) {
        $ws.Range('A1:C1000').Clear() | Out-Null
        $ws.Range("A1:A$($list.Count + 2)").NumberFormat = '@'
        $ws.Cells.Item(1, 1).Value2 = 'h'
        for ($i = 0; $i -lt $list.Count; $i++) { $ws.Cells.Item($i + 2, 1).Value2 = [string]$list[$i] }
        $ws.Range('A1:A' + ($list.Count + 1))
    }
    Write-Host "loaded"
    foreach ($mode in @(
        @{ name = 'ascending'; order = 1; matchCase = $false },
        @{ name = 'descending'; order = 2; matchCase = $false },
        @{ name = 'ascendingCase'; order = 1; matchCase = $true })) {
        Load-Items $ws $inp | Out-Null
        $rng = $ws.Range("A1:A$($n + 1)")
        $sort = $ws.Sort
        $sort.SortFields.Clear()
        $null = $sort.SortFields.Add($ws.Range("A2:A$($n + 1)"), 0, $mode.order)
        $sort.SetRange($rng); $sort.Header = 1; $sort.MatchCase = $mode.matchCase; $sort.Orientation = 1; $sort.Apply()
        $out = @(); for ($i = 0; $i -lt $n; $i++) { $out += [string]$ws.Cells.Item($i + 2, 1).Value2 }
        $result[$mode.name] = $out; Write-Host "sorted $($mode.name)"
    }
    # Find: values to search in, queries, options.
    $hay = @('Resume',('R'+(U 0xE9)+'sum'+(U 0xE9)),'resume','co-op','coop',"co'op",('Stra'+(U 0xDF)+'e'),'Strasse',((U 0xFF21)+'BC'),'ABC','abc',(U 0xFF71),(U 0x30A2),(U 0x3042),'a1','A1','x~y','x*y','a b','a  b','ab',('nai'+(U 0xEF)+'ve'),'naive','fi',(U 0xFB01),'i',(U 0x131),'I',(U 0x130),('sigma'+(U 0x3C2)),('sigma'+(U 0x3C3)),('sigma'+(U 0x3A3)),(U 0xFF41),'ae',(U 0xE6),(U 0x17F),'k',(U 0x212A),('Caf'+(U 0xE9)),('Cafe'+(U 0x301)),'ss',(U 0xDF))
    Load-Items $ws $hay | Out-Null
    $queries = @('resume',('r'+(U 0xE9)+'sum'+(U 0xE9)),'Resume','coop','co-op','op',"co'op",'strasse',('stra'+(U 0xDF)+'e'),'abc',((U 0xFF41)+'bc'),'a','a1','a b','b','fi','e','i',(U 0x131),('sigma'+(U 0x3C3)),'x~y','x~*y','?bc','a?',' b','naive',('nai'+(U 0xEF)+'ve'),'ae','ss',(U 0xDF),'k',(U 0xFF41),('Caf'+(U 0xE9)),'cafe')
    $finds = @()
    foreach ($lookAt in @(1, 2)) {      # xlWhole = 1, xlPart = 2
        foreach ($mc in @($false, $true)) {
            foreach ($q in $queries) {
                $range = $ws.Range('A2:A' + ($hay.Count + 1))
                $hits = @(); $first = $range.Find($q, [System.Reflection.Missing]::Value, -4163, $lookAt, 1, 1, $mc)
                if ($first) { $addr = $first.Address(); $cur = $first
                    do { $hits += [int]($cur.Row - 2); $cur = $range.FindNext($cur) } while ($cur -and $cur.Address() -ne $addr) }
                $finds += [ordered]@{ query = $q; lookAt = $(if ($lookAt -eq 1) { 'whole' } else { 'part' }); matchCase = $mc; hits = $hits }
            }
        }
    }
    $result['haystack'] = $hay
    $result['finds'] = $finds
    $wb.Close($false)
} finally { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
$result | ConvertTo-Json -Depth 6 | Set-Content -Path $OutputFile -Encoding UTF8
