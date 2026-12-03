# Records how desktop Excel moves stored references for row/column inserts and deletes and for
# Insert/Delete cells (a band shift): sort states, Data > Consolidate sources, and ranges that
# straddle a band edge. Uses its own hidden Excel instance and temporary workbooks only.
param([string]$OutputFile = (Join-Path $env:TEMP 'xlsx-structural-shifts.json'))
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Invoke-Retry([scriptblock]$Action) {
    for ($i = 0; $i -lt 20; $i++) {
        try { return & $Action } catch {
            if ($_.Exception.Message -match '0x80010001|RPC_E_CALL_REJECTED|rejected') { Start-Sleep -Milliseconds 300; continue }
            throw
        }
    }
}

function Read-Part([string]$File, [string]$Pattern) {
    $zip = [IO.Compression.ZipFile]::OpenRead($File)
    try {
        $out = @()
        foreach ($e in $zip.Entries) {
            if ($e.FullName -match $Pattern) {
                $r = New-Object IO.StreamReader($e.Open())
                $out += @{ part = $e.FullName; xml = $r.ReadToEnd() }
                $r.Close()
            }
        }
        return $out
    } finally { $zip.Dispose() }
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$tmp = Join-Path $env:TEMP ('shifts-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tmp | Out-Null
$sortCases = @(); $consolidateCases = @(); $bandCases = @()

function New-Book {
    $wb = $excel.Workbooks.Add()
    while ($wb.Worksheets.Count -lt 2) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    $wb.Worksheets.Item(1).Name = 'S'
    $wb.Worksheets.Item(2).Name = 'Src'
    return $wb
}

function Fill-Data($ws) {
    for ($r = 1; $r -le 9; $r++) { for ($c = 1; $c -le 5; $c++) {
        $cell = $ws.Range(([string][char](64 + $c)) + $r)
        if ($r -eq 1) { $cell.Value2 = 'H' + $c } else { $cell.Value2 = [double](($r * 7 + $c * 3) % 11) }
    } }
}

# ---- sort states ---------------------------------------------------------------------------
$sortOps = @(
    @{ n = 'insert-col-before-range'; f = { param($ws) $ws.Columns('A').Insert() } },
    @{ n = 'insert-col-at-B'; f = { param($ws) $ws.Columns('B').Insert() } },
    @{ n = 'insert-col-at-C'; f = { param($ws) $ws.Columns('C').Insert() } },
    @{ n = 'delete-col-A'; f = { param($ws) $ws.Columns('A').Delete() } },
    @{ n = 'delete-col-B-key'; f = { param($ws) $ws.Columns('B').Delete() } },
    @{ n = 'delete-col-C-nonkey'; f = { param($ws) $ws.Columns('C').Delete() } },
    @{ n = 'delete-col-D-key'; f = { param($ws) $ws.Columns('D').Delete() } },
    @{ n = 'delete-col-B-and-D'; f = { param($ws) $ws.Range('B:B,D:D').Delete() } },
    @{ n = 'delete-col-E-after-range'; f = { param($ws) $ws.Columns('E').Delete() } },
    @{ n = 'insert-row-1'; f = { param($ws) $ws.Rows(1).Insert() } },
    @{ n = 'insert-row-4'; f = { param($ws) $ws.Rows(4).Insert() } },
    @{ n = 'delete-row-1-header'; f = { param($ws) $ws.Rows(1).Delete() } },
    @{ n = 'delete-row-4'; f = { param($ws) $ws.Rows(4).Delete() } },
    @{ n = 'delete-row-9-last'; f = { param($ws) $ws.Rows(9).Delete() } },
    @{ n = 'delete-rows-2-to-9'; f = { param($ws) $ws.Rows('2:9').Delete() } }
)
foreach ($host_ in @('sheet', 'autofilter', 'table')) {
    foreach ($op in $sortOps) {
        $wb = New-Book
        try {
            $ws = $wb.Worksheets.Item(1)
            Fill-Data $ws
            $rng = $ws.Range('A1:D9')
            switch ($host_) {
                'sheet' {
                    $ws.Sort.SortFields.Clear()
                    [void]$ws.Sort.SortFields.Add($ws.Range('B2:B9'), 0, 1)
                    [void]$ws.Sort.SortFields.Add($ws.Range('D2:D9'), 0, 2)
                    $ws.Sort.SetRange($rng); $ws.Sort.Header = 1; $ws.Sort.Apply()
                }
                'autofilter' {
                    [void]$rng.AutoFilter(1)
                    $ws.AutoFilter.Sort.SortFields.Clear()
                    [void]$ws.AutoFilter.Sort.SortFields.Add($ws.Range('B2:B9'), 0, 1)
                    [void]$ws.AutoFilter.Sort.SortFields.Add($ws.Range('D2:D9'), 0, 2)
                    $ws.AutoFilter.Sort.Header = 1; $ws.AutoFilter.Sort.Apply()
                }
                'table' {
                    $lo = $ws.ListObjects.Add(1, $rng, $null, 1)
                    $lo.Sort.SortFields.Clear()
                    [void]$lo.Sort.SortFields.Add($ws.Range('B2:B9'), 0, 1)
                    [void]$lo.Sort.SortFields.Add($ws.Range('D2:D9'), 0, 2)
                    $lo.Sort.Header = 1; $lo.Sort.Apply()
                }
            }
            $err = $null
            try { Invoke-Retry { & $op.f $ws } } catch { $err = $_.Exception.Message }
            $file = Join-Path $tmp ("sort-$host_-" + $op.n + '.xlsx')
            $wb.SaveCopyAs($file)
            $parts = Read-Part $file '^xl/(worksheets/sheet1|tables/table1)\.xml$'
            $xml = ($parts | ForEach-Object { $_.xml }) -join ''
            $states = [regex]::Matches($xml, '<sortState[\s\S]*?</sortState>') | ForEach-Object { $_.Value }
            $sortCases += @{ host = $host_; op = $op.n; error = $err; sortState = @($states) }
        } finally { $wb.Close($false) }
    }
}

# ---- sort state whose header is not on row 1 (start row behaviour) ------------------------------
$offsetOps = @(
    @{ n = 'delete-row-1'; f = { param($ws) $ws.Rows(1).Delete() } },
    @{ n = 'delete-rows-1-to-2'; f = { param($ws) $ws.Rows('1:2').Delete() } },
    @{ n = 'delete-row-4-above-header'; f = { param($ws) $ws.Rows(4).Delete() } },
    @{ n = 'delete-row-5-header'; f = { param($ws) $ws.Rows(5).Delete() } },
    @{ n = 'delete-rows-4-to-5'; f = { param($ws) $ws.Rows('4:5').Delete() } },
    @{ n = 'delete-row-6-first-data'; f = { param($ws) $ws.Rows(6).Delete() } },
    @{ n = 'delete-rows-3-to-6'; f = { param($ws) $ws.Rows('3:6').Delete() } },
    @{ n = 'delete-rows-5-to-7'; f = { param($ws) $ws.Rows('5:7').Delete() } },
    @{ n = 'delete-rows-12-to-14-tail'; f = { param($ws) $ws.Rows('12:14').Delete() } },
    @{ n = 'insert-row-5-header'; f = { param($ws) $ws.Rows(5).Insert() } },
    @{ n = 'insert-row-6-first-data'; f = { param($ws) $ws.Rows(6).Insert() } }
)
$offsetCases = @()
foreach ($op in $offsetOps) {
    $wb = New-Book
    try {
        $ws = $wb.Worksheets.Item(1)
        for ($r = 5; $r -le 13; $r++) { for ($c = 1; $c -le 4; $c++) {
            $cell = $ws.Range(([string][char](64 + $c)) + $r)
            if ($r -eq 5) { $cell.Value2 = 'H' + $c } else { $cell.Value2 = [double](($r * 7 + $c * 3) % 11) }
        } }
        $ws.Sort.SortFields.Clear()
        [void]$ws.Sort.SortFields.Add($ws.Range('B6:B13'), 0, 1)
        $ws.Sort.SetRange($ws.Range('A5:D13')); $ws.Sort.Header = 1; $ws.Sort.Apply()
        $err = $null
        try { Invoke-Retry { & $op.f $ws } } catch { $err = $_.Exception.Message }
        $file = Join-Path $tmp ('off-' + $op.n + '.xlsx')
        $wb.SaveCopyAs($file)
        $xml = (Read-Part $file '^xl/worksheets/sheet1\.xml$' | ForEach-Object { $_.xml }) -join ''
        $st = [regex]::Matches($xml, '<sortState[\s\S]*?</sortState>') | ForEach-Object { $_.Value }
        $offsetCases += @{ op = $op.n; error = $err; sortState = @($st) }
    } finally { $wb.Close($false) }
}

# ---- sort state without a header row ---------------------------------------------------------
$noHeaderOps = @(
    @{ n = 'delete-row-4-above'; f = { param($ws) $ws.Rows(4).Delete() } },
    @{ n = 'delete-row-5-first'; f = { param($ws) $ws.Rows(5).Delete() } },
    @{ n = 'delete-rows-4-to-5'; f = { param($ws) $ws.Rows('4:5').Delete() } },
    @{ n = 'insert-row-5-first'; f = { param($ws) $ws.Rows(5).Insert() } },
    @{ n = 'insert-row-6'; f = { param($ws) $ws.Rows(6).Insert() } }
)
$noHeaderCases = @()
foreach ($op in $noHeaderOps) {
    $wb = New-Book
    try {
        $ws = $wb.Worksheets.Item(1)
        for ($r = 5; $r -le 13; $r++) { for ($c = 1; $c -le 4; $c++) {
            $ws.Range(([string][char](64 + $c)) + $r).Value2 = [double](($r * 7 + $c * 3) % 11)
        } }
        $ws.Sort.SortFields.Clear()
        [void]$ws.Sort.SortFields.Add($ws.Range('B5:B13'), 0, 1)
        $ws.Sort.SetRange($ws.Range('A5:D13')); $ws.Sort.Header = 2; $ws.Sort.Apply()
        $err = $null
        try { Invoke-Retry { & $op.f $ws } } catch { $err = $_.Exception.Message }
        $file = Join-Path $tmp ('nohdr-' + $op.n + '.xlsx')
        $wb.SaveCopyAs($file)
        $xml = (Read-Part $file '^xl/worksheets/sheet1\.xml$' | ForEach-Object { $_.xml }) -join ''
        $st = [regex]::Matches($xml, '<sortState[\s\S]*?</sortState>') | ForEach-Object { $_.Value }
        $noHeaderCases += @{ op = $op.n; error = $err; sortState = @($st) }
    } finally { $wb.Close($false) }
}

# ---- sort states loaded from a file, then shifted ----------------------------------------------
# Header-less sorts with data above the range, and header sorts, saved, reopened and edited.
$reloadCases = @()
foreach ($hdr in @(1, 2)) {
    foreach ($op in $noHeaderOps + @(@{ n = 'delete-row-5-or-header'; f = { param($ws) $ws.Rows(5).Delete() } })) {
        $wb = New-Book
        try {
            $ws = $wb.Worksheets.Item(1)
            for ($r = 1; $r -le 13; $r++) { for ($c = 1; $c -le 4; $c++) {
                $ws.Range(([string][char](64 + $c)) + $r).Value2 = [double](($r * 7 + $c * 3) % 11)
            } }
            if ($hdr -eq 1) { for ($c = 1; $c -le 4; $c++) { $ws.Range(([string][char](64 + $c)) + '5').Value2 = 'H' + $c } }
            $ws.Sort.SortFields.Clear()
            [void]$ws.Sort.SortFields.Add($ws.Range('B5:B13'), 0, 1)
            $ws.Sort.SetRange($ws.Range('A5:D13')); $ws.Sort.Header = $hdr; $ws.Sort.Apply()
            $first = Join-Path $tmp ('reload-a-' + [guid]::NewGuid().ToString('N') + '.xlsx')
            $wb.SaveCopyAs($first)
        } finally { $wb.Close($false) }
        $wb2 = $excel.Workbooks.Open($first)
        try {
            $ws = $wb2.Worksheets.Item(1)
            $err = $null
            try { Invoke-Retry { & $op.f $ws } } catch { $err = $_.Exception.Message }
            $second = Join-Path $tmp ('reload-b-' + [guid]::NewGuid().ToString('N') + '.xlsx')
            $wb2.SaveCopyAs($second)
            $xml = (Read-Part $second '^xl/worksheets/sheet1\.xml$' | ForEach-Object { $_.xml }) -join ''
            $st = [regex]::Matches($xml, '<sortState[\s\S]*?</sortState>') | ForEach-Object { $_.Value }
            $reloadCases += @{ header = ($hdr -eq 1); op = $op.n; error = $err; sortState = @($st) }
        } finally { $wb2.Close($false) }
    }
}

# ---- sort states and Insert/Delete cells (a band) ---------------------------------------------
$sortBandOps = @(
    @{ n = 'insert-down-A3:D3'; f = { param($ws) [void]$ws.Range('A3:D3').Insert(-4121) } },
    @{ n = 'delete-up-A3:D3'; f = { param($ws) [void]$ws.Range('A3:D3').Delete(-4162) } },
    @{ n = 'insert-down-A1:D1-above'; f = { param($ws) [void]$ws.Range('A1:D1').Insert(-4121) } },
    @{ n = 'delete-up-A2:D2'; f = { param($ws) [void]$ws.Range('A2:D2').Delete(-4162) } },
    @{ n = 'insert-down-A3:F3-wider'; f = { param($ws) [void]$ws.Range('A3:F3').Insert(-4121) } },
    @{ n = 'insert-down-B3:C3-partial'; f = { param($ws) [void]$ws.Range('B3:C3').Insert(-4121) } },
    @{ n = 'delete-up-B3:C3-partial'; f = { param($ws) [void]$ws.Range('B3:C3').Delete(-4162) } },
    @{ n = 'insert-right-A2:A9'; f = { param($ws) [void]$ws.Range('A2:A9').Insert(-4161) } },
    @{ n = 'delete-left-A2:A9'; f = { param($ws) [void]$ws.Range('A2:A9').Delete(-4159) } },
    @{ n = 'insert-right-A1:A9-with-header'; f = { param($ws) [void]$ws.Range('A1:A9').Insert(-4161) } },
    @{ n = 'insert-right-A3:A4-partial'; f = { param($ws) [void]$ws.Range('A3:A4').Insert(-4161) } }
)
$sortBandCases = @()
foreach ($host_ in @('sheet', 'autofilter')) {
    foreach ($op in $sortBandOps) {
        $wb = New-Book
        try {
            $ws = $wb.Worksheets.Item(1)
            Fill-Data $ws
            $rng = $ws.Range('A1:D9')
            if ($host_ -eq 'sheet') {
                $ws.Sort.SortFields.Clear()
                [void]$ws.Sort.SortFields.Add($ws.Range('B2:B9'), 0, 1)
                $ws.Sort.SetRange($rng); $ws.Sort.Header = 1; $ws.Sort.Apply()
            } else {
                [void]$rng.AutoFilter(1)
                $ws.AutoFilter.Sort.SortFields.Clear()
                [void]$ws.AutoFilter.Sort.SortFields.Add($ws.Range('B2:B9'), 0, 1)
                $ws.AutoFilter.Sort.Header = 1; $ws.AutoFilter.Sort.Apply()
            }
            $err = $null
            try { Invoke-Retry { & $op.f $ws } } catch { $err = $_.Exception.Message }
            $file = Join-Path $tmp ('sortband-' + [guid]::NewGuid().ToString('N') + '.xlsx')
            $wb.SaveCopyAs($file)
            $xml = (Read-Part $file '^xl/worksheets/sheet1\.xml$' | ForEach-Object { $_.xml }) -join ''
            $st = [regex]::Matches($xml, '<sortState[\s\S]*?</sortState>') | ForEach-Object { $_.Value }
            $sortBandCases += @{ host = $host_; op = $op.n; error = $err; sortState = @($st) }
        } finally { $wb.Close($false) }
    }
}

# ---- Data > Consolidate sources --------------------------------------------------------------
$consOps = @(
    @{ n = 'src-insert-row-1'; f = { param($s) $s.Rows(1).Insert() } },
    @{ n = 'src-insert-row-3-inside-first'; f = { param($s) $s.Rows(3).Insert() } },
    @{ n = 'src-insert-row-5-between'; f = { param($s) $s.Rows(5).Insert() } },
    @{ n = 'src-insert-row-6-top-of-second'; f = { param($s) $s.Rows(6).Insert() } },
    @{ n = 'src-insert-row-10-after'; f = { param($s) $s.Rows(10).Insert() } },
    @{ n = 'src-delete-row-1'; f = { param($s) $s.Rows(1).Delete() } },
    @{ n = 'src-delete-row-3'; f = { param($s) $s.Rows(3).Delete() } },
    @{ n = 'src-delete-row-5-between'; f = { param($s) $s.Rows(5).Delete() } },
    @{ n = 'src-delete-row-4-last-of-first'; f = { param($s) $s.Rows(4).Delete() } },
    @{ n = 'src-delete-rows-1-to-4-whole-first'; f = { param($s) $s.Rows('1:4').Delete() } },
    @{ n = 'src-delete-rows-6-to-9-whole-second'; f = { param($s) $s.Rows('6:9').Delete() } },
    @{ n = 'src-insert-col-1'; f = { param($s) $s.Columns('A').Insert() } },
    @{ n = 'src-insert-col-2'; f = { param($s) $s.Columns('B').Insert() } },
    @{ n = 'src-insert-col-4-after'; f = { param($s) $s.Columns('D').Insert() } },
    @{ n = 'src-delete-col-1'; f = { param($s) $s.Columns('A').Delete() } },
    @{ n = 'src-delete-col-2'; f = { param($s) $s.Columns('B').Delete() } },
    @{ n = 'src-delete-col-3-last'; f = { param($s) $s.Columns('C').Delete() } },
    @{ n = 'src-delete-cols-1-to-3-all'; f = { param($s) $s.Columns('A:C').Delete() } },
    @{ n = 'dest-insert-row-1'; f = { param($s, $d) $d.Rows(1).Insert() } }
)
foreach ($op in $consOps) {
    $wb = New-Book
    try {
        $d = $wb.Worksheets.Item(1); $s = $wb.Worksheets.Item(2)
        Fill-Data $s
        [void]$d.Range('K1').Consolidate(@('Src!R1C1:R4C3', 'Src!R6C1:R9C3'), -4157, $true, $true, $false)
        $err = $null
        try { Invoke-Retry { & $op.f $s $d } } catch { $err = $_.Exception.Message }
        $file = Join-Path $tmp ("cons-" + $op.n + '.xlsx')
        $wb.SaveCopyAs($file)
        $parts = Read-Part $file '^xl/worksheets/sheet\d\.xml$'
        $xml = ($parts | ForEach-Object { $_.xml }) -join ''
        $m = [regex]::Matches($xml, '<dataConsolidate[\s\S]*?</dataConsolidate>') | ForEach-Object { $_.Value }
        $consolidateCases += @{ op = $op.n; error = $err; dataConsolidate = @($m) }
    } finally { $wb.Close($false) }
}

# ---- band shifts over straddling ranges -----------------------------------------------------
function Setup-Object($wb, $ws, [string]$kind, [string]$obj) {
    $ws.Range('B2:D6').Value2 = 1
    foreach ($c in 'B2', 'C2', 'D2') { $ws.Range($c).Value2 = 'h' + $c }
    if ($kind -in 'cf-rel', 'dv-rel', 'cf-multi', 'dv-multi') {
        # Values alternate so a rule that tests the wrong cell shows in the per-cell results.
        for ($r = 2; $r -le 6; $r++) { for ($c = 2; $c -le 4; $c++) {
            $ws.Range(([string][char](64 + $c)) + $r).Value2 = [double]((($r + $c) % 2))
        } }
        [void]$ws.Activate()
        [void]$ws.Range('B2').Select()
    }
    switch ($kind) {
        'cf-rel' { $fc = $ws.Range($obj).FormatConditions.Add(2, 0, '=B2>0'); $fc.Interior.Color = 255 }
        'cf-multi' { $fc = $ws.Range('B2:B6,D2:D6').FormatConditions.Add(2, 0, '=B2>0'); $fc.Interior.Color = 255 }
        'dv-multi' { $ws.Range('B2:B6,D2:D6').Validation.Add(7, 1, 1, '=B2>0') }
        'dv-rel' { $ws.Range($obj).Validation.Add(7, 1, 1, '=B2>0') }
        'merge' { $ws.Range($obj).Merge() }
        'cf' { [void]$ws.Range($obj).FormatConditions.Add(1, 5, '=0') }
        'dv' { $ws.Range($obj).Validation.Add(1, 1, 1, '0', '100') }
        'name-workbook' { [void]$wb.Names.Add('Nm', "=S!$($ws.Range($obj).Address())") }
        'name-sheet' { [void]$ws.Names.Add('Ns', "=S!$($ws.Range($obj).Address())") }
        'table' { [void]$ws.ListObjects.Add(1, $ws.Range($obj), $null, 1) }
        'autofilter' { [void]$ws.Range($obj).AutoFilter(1) }
        'autofilter-criteria' { [void]$ws.Range($obj).AutoFilter(1, '>0') }
        'printarea' { $ws.PageSetup.PrintArea = $obj }
    }
}
function Read-Object($wb, $ws, [string]$kind) {
    switch ($kind) {
        'merge' {
            $set = @{}
            foreach ($cell in $ws.Range('A1:H12').Cells) { if ($cell.MergeCells) { $set[$cell.MergeArea.Address($false, $false)] = 1 } }
            return @($set.Keys)
        }
        { $_ -in 'cf', 'cf-rel', 'cf-multi' } { $a = @(); foreach ($fc in $ws.Cells.FormatConditions) { $a += $fc.AppliesTo.Address($false, $false) }; return $a }
        { $_ -in 'dv', 'dv-rel', 'dv-multi' } { try { return @($ws.Cells.SpecialCells(-4174).Address($false, $false)) } catch { return @() } }
        'name-workbook' { try { return @($wb.Names.Item('Nm').RefersTo) } catch { return @('<deleted>') } }
        'name-sheet' { try { return @($ws.Names.Item('Ns').RefersTo) } catch { return @('<deleted>') } }
        'table' { if ($ws.ListObjects.Count) { return @($ws.ListObjects.Item(1).Range.Address($false, $false)) } else { return @() } }
        { $_ -in 'autofilter', 'autofilter-criteria' } { if ($ws.AutoFilterMode) { return @($ws.AutoFilter.Range.Address($false, $false)) } else { return @() } }
        'printarea' { return @($ws.PageSetup.PrintArea) }
    }
}
$kinds = @('merge', 'cf', 'dv', 'cf-rel', 'dv-rel', 'cf-multi', 'dv-multi', 'name-workbook', 'name-sheet', 'table', 'autofilter', 'autofilter-criteria', 'printarea')
$objectRange = 'B2:D6'
$bands = @(
    @{ n = 'inside-across'; band = 'C3:C3' },
    @{ n = 'right-edge-straddle'; band = 'C3:E3' },
    @{ n = 'left-edge-straddle'; band = 'A3:C3' },
    @{ n = 'contains'; band = 'A3:F3' },
    @{ n = 'exact-columns'; band = 'B3:D3' },
    @{ n = 'disjoint'; band = 'F3:G3' },
    @{ n = 'band-starts-above-object'; band = 'C1:C1' },
    @{ n = 'band-d1'; band = 'D1:D1' },
    @{ n = 'band-b1'; band = 'B1:B1' },
    @{ n = 'tall-below'; band = 'C5:C9' },
    @{ n = 'tall-full'; band = 'C3:C9' }
)
$verbs = @(
    @{ n = 'insert-down'; call = { param($r) [void]$r.Insert(-4121) } },
    @{ n = 'delete-up'; call = { param($r) [void]$r.Delete(-4162) } }
)
# insert right / delete left use row bands (transposed): object B2:D6, rows straddle.
$rowBands = @(
    @{ n = 'inside-across'; band = 'C3:C3' },
    @{ n = 'bottom-edge-straddle'; band = 'C4:C8' },
    @{ n = 'top-edge-straddle'; band = 'C1:C3' },
    @{ n = 'contains'; band = 'C1:C8' },
    @{ n = 'exact-rows'; band = 'C2:C6' },
    @{ n = 'disjoint'; band = 'C8:C9' },
    @{ n = 'wide-beyond'; band = 'C3:F3' }
)
$hverbs = @(
    @{ n = 'insert-right'; call = { param($r) [void]$r.Insert(-4161) } },
    @{ n = 'delete-left'; call = { param($r) [void]$r.Delete(-4159) } }
)
function Run-Band($kind, $verb, $bandName, $bandAddr) {
    $wb = New-Book
    try {
        $ws = $wb.Worksheets.Item(1)
        [void](Setup-Object $wb $ws $kind $objectRange)
        $before = Read-Object $wb $ws $kind
        $err = $null
        try { Invoke-Retry { & $verb.call $ws.Range($bandAddr) } } catch { $err = $_.Exception.Message }
        $after = Read-Object $wb $ws $kind
        $file = Join-Path $tmp ('band-' + [guid]::NewGuid().ToString('N') + '.xlsx')
        $wb.SaveCopyAs($file)
        $xml = (Read-Part $file '^xl/(workbook|worksheets/sheet1)\.xml$' | ForEach-Object { $_.xml }) -join ''
        $stored = @([regex]::Matches($xml, '<(mergeCell |autoFilter |definedName )[^>]*>(?:[^<]*</definedName>)?') | ForEach-Object { $_.Value })
        $stored += @([regex]::Matches($xml, '<conditionalFormatting[\s\S]*?</conditionalFormatting>|<dataValidation [\s\S]*?</dataValidation>') | ForEach-Object { $_.Value })
        $case = @{ kind = $kind; verb = $verb.n; band = $bandName; bandRange = $bandAddr; object = $objectRange; before = @($before); after = @($after); stored = $stored; error = $err }
        # Which cells the rule formats / rejects, and (tables) what the cells and columns hold.
        if ($kind -in 'cf-rel', 'dv-rel', 'cf-multi', 'dv-multi') {
            $flags = @()
            foreach ($cell in $ws.Range('A1:H12').Cells) {
                $hit = $false
                if ($kind -in 'cf-rel', 'cf-multi') { $hit = ($cell.DisplayFormat.Interior.Color -eq 255) }
                else { try { $hit = [bool]$cell.Validation.Value } catch { $hit = $false } }
                if ($hit) { $flags += $cell.Address($false, $false) }
            }
            $case.flags = $flags
        }
        if ($kind -eq 'table') {
            $vals = [ordered]@{}
            foreach ($cell in $ws.Range('A1:G10').Cells) { if ($null -ne $cell.Value2) { $vals[$cell.Address($false, $false)] = [string]$cell.Value2 } }
            $case.cells = $vals
            $case.columns = @(); if ($ws.ListObjects.Count) { foreach ($lc in $ws.ListObjects.Item(1).ListColumns) { $case.columns += $lc.Name } }
        }
        return $case
    } finally { $wb.Close($false) }
}
foreach ($k in $kinds) {
    foreach ($v in $verbs) { foreach ($b in $bands) { $bandCases += Run-Band $k $v $b.n $b.band } }
    foreach ($v in $hverbs) { foreach ($b in $rowBands) { $bandCases += Run-Band $k $v $b.n $b.band } }
}

# ---- rules with several ranges, formulas rewritten per range ---------------------------------
# Excel rewrites a rule's relative formula for each of its ranges as the cells move, then keeps one
# rule when every range gives the same formula and splits it into one rule per formula otherwise.
$multiSpecs = @(
    @{ n = 'delete-b1-anchor-range-start'; ranges = 'B1:B5,D2:D6'; active = 'B1'; formula = '=B1>0'; band = 'B1:B1'; verb = 'delete-up' },
    @{ n = 'delete-d1-split'; ranges = 'B2:B6,D2:D6'; active = 'B2'; formula = '=D2>0'; band = 'D1:D1'; verb = 'delete-up' },
    @{ n = 'delete-b1-split'; ranges = 'B1:B5,D2:D6'; active = 'B1'; formula = '=D1>0'; band = 'B1:B1'; verb = 'delete-up' },
    @{ n = 'insert-d1-split'; ranges = 'B2:B6,D2:D6'; active = 'B2'; formula = '=D2>0'; band = 'D1:D1'; verb = 'insert-down' },
    @{ n = 'insert-b1-split'; ranges = 'B1:B5,D2:D6'; active = 'B1'; formula = '=D1>0'; band = 'B1:B1'; verb = 'insert-down' },
    @{ n = 'insert-b1-self'; ranges = 'B1:B5,D2:D6'; active = 'B1'; formula = '=B1>0'; band = 'B1:B1'; verb = 'insert-down' },
    @{ n = 'delete-anchor-in-no-range'; ranges = 'B3:B5,D1:D2'; active = 'B1'; formula = '=B1>0'; band = 'B1:B1'; verb = 'delete-up'; knownGap = $true }
)
$multiRuleCases = @()
foreach ($spec in $multiSpecs) {
    foreach ($kind in 'cf', 'dv') {
        $wb = New-Book
        try {
            $ws = $wb.Worksheets.Item(1)
            for ($r = 1; $r -le 7; $r++) { for ($c = 2; $c -le 4; $c++) {
                $ws.Range(([string][char](64 + $c)) + $r).Value2 = [double]((($r + $c) % 2))
            } }
            [void]$ws.Activate()
            [void]$ws.Range($spec.active).Select()
            if ($kind -eq 'cf') { $fc = $ws.Range($spec.ranges).FormatConditions.Add(2, 0, $spec.formula); $fc.Interior.Color = 255 }
            else { $ws.Range($spec.ranges).Validation.Add(7, 1, 1, $spec.formula) }
            $err = $null
            try {
                Invoke-Retry {
                    if ($spec.verb -eq 'delete-up') { [void]$ws.Range($spec.band).Delete(-4162) } else { [void]$ws.Range($spec.band).Insert(-4121) }
                }
            } catch { $err = $_.Exception.Message }
            $file = Join-Path $tmp ('multi-' + [guid]::NewGuid().ToString('N') + '.xlsx')
            $wb.SaveCopyAs($file)
            $xml = (Read-Part $file '^xl/worksheets/sheet1\.xml$' | ForEach-Object { $_.xml }) -join ''
            $stored = @([regex]::Matches($xml, '<conditionalFormatting[\s\S]*?</conditionalFormatting>|<dataValidation [\s\S]*?</dataValidation>') | ForEach-Object { $_.Value })
            $flags = @()
            foreach ($cell in $ws.Range('A1:H12').Cells) {
                $hit = $false
                if ($kind -eq 'cf') { $hit = ($cell.DisplayFormat.Interior.Color -eq 255) }
                else { try { $hit = [bool]$cell.Validation.Value } catch { $hit = $false } }
                if ($hit) { $flags += $cell.Address($false, $false) }
            }
            $multiRuleCases += @{ kind = $kind; name = $spec.n; ranges = $spec.ranges; formula = $spec.formula; band = $spec.band; verb = $spec.verb; knownGap = [bool]$spec.knownGap; error = $err; stored = $stored; flags = $flags }
        } finally { $wb.Close($false) }
    }
}

@{ version = $excel.Version; build = $excel.Build; sort = $sortCases; sortOffset = $offsetCases; sortNoHeader = $noHeaderCases; sortReload = $reloadCases; sortBand = $sortBandCases; consolidate = $consolidateCases; band = $bandCases; multiRule = $multiRuleCases } |
    ConvertTo-Json -Depth 8 |
    ForEach-Object { $_ -replace ' xmlns:xlrd2=\\"[^"\\]*\\"', '' -replace ' xr:uid=\\"[^"\\]*\\"', '' } |
    Set-Content -LiteralPath $OutputFile -Encoding utf8
Write-Output ("Excel $($excel.Version): sort=$($sortCases.Count) consolidate=$($consolidateCases.Count) band=$($bandCases.Count)")
$excel.Quit()
[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
Remove-Item -Recurse -Force $tmp -ErrorAction SilentlyContinue
