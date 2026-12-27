# How Visio draws the line patterns, fill patterns and line ends a drawing defines itself (pattern
# masters): each mode of PatternFlags on straight, bent and curved lines, on turned and mirrored
# shapes and on a page with a drawing scale. Samples the PNG export on a grid and writes each case as
# rows of letters, top row first: a letter for each colour, '.' for white, '?' for the edge between two.
# Uses an invisible Visio instance of its own.
param([string]$OutputDirectory = (Join-Path $env:TEMP ('visio-patterns-' + [guid]::NewGuid())))
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'visio-native-pixels.ps1')
New-Item -ItemType Directory -Force $OutputDirectory | Out-Null
$OutputDirectory = (Resolve-Path $OutputDirectory).Path
$ppi = 300
$step = 0.04
$palette = [ordered]@{
    '.' = 255, 255, 255; O = 255, 200, 0; G = 0, 128, 0; R = 255, 0, 0; B = 180, 220, 255; D = 0, 100, 0; Y = 128, 164, 0
}
$app = New-Object -ComObject Visio.InvisibleApp
try {
    $app.AlertResponse = 7
    $document = $app.Documents.Add('')
    function Set-Cells($shape, $cells) {
        foreach ($cell in $cells.GetEnumerator()) { $shape.CellsU($cell.Key).FormulaForceU = [string]$cell.Value }
    }

    # Pattern masters. Black and white parts take the colours of the shape that uses them.
    function Add-Box($page, [double[]]$at, [string]$color) {
        $box = $page.DrawRectangle($at[0], $at[1], $at[2], $at[3])
        Set-Cells $box @{ LinePattern = 0; FillForegnd = $color }
        $box
    }
    function Set-Stops($shape, $stops) {
        try { $shape.AddSection(249) | Out-Null } catch { $null = $_ }
        while ($shape.RowCount(249) -gt 0) { $shape.DeleteRow(249, 0) }
        for ($i = 0; $i -lt $stops.Count; $i++) {
            $shape.AddRow(249, $i, 0) | Out-Null
            $shape.CellsSRC(249, $i, 0).FormulaForceU = $stops[$i][0]
            $shape.CellsSRC(249, $i, 1).FormulaForceU = '0%'
            $shape.CellsSRC(249, $i, 2).FormulaForceU = $stops[$i][1]
        }
        Set-Cells $shape @{ FillGradientEnabled = 1; FillGradientDir = 0; FillGradientAngle = '90 deg' }
    }
    $orange = 'RGB(255,200,0)'; $red = 'RGB(255,0,0)'
    $drawings = @{
        bar = {
            param($page)
            Add-Box $page (0.8, 0.9, 1.2, 1.1) $orange | Out-Null
            Add-Box $page (0.8, 0.9, 1.0, 1.0) '0' | Out-Null
            Add-Box $page (1.1, 1.0, 1.2, 1.1) $red | Out-Null
        }
        tile = {
            param($page)
            Add-Box $page (0.8, 0.9, 1.1, 1.1) $orange | Out-Null
            Add-Box $page (0.8, 0.9, 0.95, 1.0) '0' | Out-Null
            Add-Box $page (0.98, 1.0, 1.1, 1.1) '1' | Out-Null
        }
        zigzag = {
            param($page)
            foreach ($part in @(0.8, 0.9, 1.0, 1.1), @(1.0, 1.1, 1.2, 0.9)) {
                $line = $page.DrawLine($part[0], $part[1], $part[2], $part[3])
                Set-Cells $line @{ LineWeight = '0.04 in'; LineColor = '0' }
            }
        }
        tube = {
            param($page)
            Set-Stops (Add-Box $page (0.8, 0.9, 1.2, 1.1) '0') @(@($red, '0%'), @($orange, '50%'), @($red, '100%'))
        }
    }
    function Add-Pattern([string]$name, [int]$flags, [string]$drawing) {
        $master = $document.Masters.Add()
        $master.NameU = $name
        $master.PatternFlags = $flags
        $page = $master.Open()
        Set-Cells $page.PageSheet @{ PageWidth = '2 in'; PageHeight = '2 in' }
        & $drawings[$drawing] $page
        # As one group: its box is what repeats.
        if ($page.Shapes.Count -gt 1) { $page.CreateSelection(1).Group() | Out-Null }
        $page.Close()
    }
    $line = 1; $end = 2; $fill = 4
    Add-Pattern 'bent' $line 'bar'
    Add-Pattern 'tiled' ($line + 16) 'bar'
    Add-Pattern 'stretched' ($line + 32) 'bar'
    Add-Pattern 'annotated' ($line + 48) 'bar'
    Add-Pattern 'bent scaled' ($line + 64) 'bar'
    Add-Pattern 'zigzag' $line 'zigzag'
    Add-Pattern 'tube' $line 'tube'
    Add-Pattern 'tiles' $fill 'tile'
    Add-Pattern 'tiles centred' ($fill + 4096) 'tile'
    Add-Pattern 'tiles stretched' ($fill + 8192) 'tile'
    Add-Pattern 'tiles scaled' ($fill + 16384) 'tile'
    Add-Pattern 'end' $end 'bar'
    Add-Pattern 'end upright' ($end + 256) 'bar'
    Add-Pattern 'end scaled' ($end + 1024) 'bar'
    # Deleted before the export.
    $gone = 'gone line', 'gone end', 'gone fill'
    for ($i = 0; $i -lt 3; $i++) { Add-Pattern $gone[$i] ($line, $end, $fill)[$i] 'bar' }

    $script:cases = @()
    $script:scale = 1
    function Get-Origin { $i = $script:index; , @((0.35 + 1.5 * ($i % 5)), (4.7 - [math]::Floor($i / 5))) }
    function Add-Case($shape, [string]$name, $cells) {
        Set-Cells $shape $cells
        $shape.NameU = $name
        $script:cases += [ordered]@{ page = $page.Name; name = $name; index = $script:index }
        $script:index++
    }
    function New-Line([double]$x0, [double]$y0, [double]$x1, [double]$y1) {
        $o = Get-Origin; $k = $script:scale
        $page.DrawLine(($o[0] + $x0) * $k, ($o[1] + $y0) * $k, ($o[0] + $x1) * $k, ($o[1] + $y1) * $k)
    }
    # An open line of (tag, x, y[, bow]) rows in inches.
    function New-Path($rows) {
        $shape = New-Line 0 0 1.2 0
        $shape.DeleteSection(10)
        $shape.AddSection(10) | Out-Null
        $shape.AddRow(10, 0, 137) | Out-Null
        for ($r = 0; $r -lt $rows.Count; $r++) {
            $shape.AddRow(10, $r + 1, $rows[$r][0]) | Out-Null
            for ($c = 1; $c -lt $rows[$r].Count; $c++) { $shape.CellsSRC(10, $r + 1, $c - 1).FormulaForceU = "$($rows[$r][$c]) in" }
        }
        $shape.CellsSRC(10, 0, 0).FormulaU = '1'
        $shape
    }
    # A box of 1 by 0.7 in whose sections are lists of (tag, x, y[, bow]) rows, filled unless $open.
    function New-Sections($sections, [switch]$open) {
        $shape = New-Box
        $shape.DeleteSection(10)
        for ($s = 0; $s -lt $sections.Count; $s++) {
            $shape.AddSection(10 + $s) | Out-Null
            $shape.AddRow(10 + $s, 0, 137) | Out-Null
            $rows = $sections[$s]
            for ($r = 0; $r -lt $rows.Count; $r++) {
                $shape.AddRow(10 + $s, $r + 1, $rows[$r][0]) | Out-Null
                for ($c = 1; $c -lt $rows[$r].Count; $c++) { $shape.CellsSRC(10 + $s, $r + 1, $c - 1).FormulaForceU = "$($rows[$r][$c]) in" }
            }
            $shape.CellsSRC(10 + $s, 0, 0).FormulaU = [string][int][bool]$open
        }
        $shape
    }
    function Get-BoxRows([double]$x0, [double]$y0, [double]$x1, [double]$y1) {
        , @(@(138, $x0, $y0), @(139, $x1, $y0), @(139, $x1, $y1), @(139, $x0, $y1), @(139, $x0, $y0))
    }
    function New-Box { $o = Get-Origin; $k = $script:scale; $page.DrawRectangle($o[0] * $k, $o[1] * $k, ($o[0] + 1) * $k, ($o[1] + 0.7) * $k) }
    function Get-LineCells([string]$name, [string]$weight = '0.2 in') { @{ LinePattern = "USE(`"$name`")"; LineWeight = $weight; LineColor = 'RGB(0,128,0)' } }
    function Get-EndCells([string]$name, [int]$size, [string]$weight = '0.08 in') {
        @{ EndArrow = "USE(`"$name`")"; EndArrowSize = $size; LineWeight = $weight; LineColor = 'RGB(0,128,0)' }
    }
    function Get-FillCells([string]$name) {
        @{ FillPattern = "USE(`"$name`")"; FillForegnd = 'RGB(180,220,255)'; FillBkgnd = 'RGB(0,100,0)'; LinePattern = 0 }
    }
    $move = 138; $to = 139; $arc = 140

    $page = $document.Pages.Item(1)
    $page.Name = 'lines'
    $script:index = 0
    Set-Cells $page.PageSheet @{ PageWidth = '8 in'; PageHeight = '5.6 in' }
    Add-VisioFrame $page 8 5.6
    foreach ($name in 'bent', 'tiled', 'stretched', 'annotated') {
        Add-Case (New-Line 0 0.3 1.1 0.3) "$name straight" (Get-LineCells $name)
        Add-Case (New-Path @(@($move, 0, 0.1), @($to, 0.7, 0.1), @($to, 0.7, 0.6), @($to, 1.1, 0.6))) "$name bends" (Get-LineCells $name)
        Add-Case (New-Path @(@($move, 0, 0.1), @($arc, 1.1, 0.1, -0.35))) "$name arc" (Get-LineCells $name)
        Add-Case (New-Line 1.1 0.3 0 0.3) "$name backwards" (Get-LineCells $name)
        Add-Case (New-Line 0 0.3 1.1 0.3) "$name mirrored" ((Get-LineCells $name) + @{ FlipY = 1 })
    }
    Add-Case (New-Line 0 0.3 1.1 0.3) 'zigzag straight' (Get-LineCells 'zigzag')
    Add-Case (New-Path @(@($move, 0, 0.1), @($arc, 1.1, 0.1, -0.35))) 'zigzag arc' (Get-LineCells 'zigzag')
    Add-Case (New-Line 0 0.3 1.1 0.3) 'half transparent' ((Get-LineCells 'bent') + @{ LineColorTrans = '50%' })
    Add-Case (New-Line 0 0.3 1.1 0.3) 'tube straight' (Get-LineCells 'tube')
    Add-Case (New-Line 0 0.3 1.1 0.3) 'line gone' (Get-LineCells 'gone line')
    $pages = @($page)

    $page = $document.Pages.Add()
    $page.Name = 'fills and ends'
    $script:index = 0
    Set-Cells $page.PageSheet @{ PageWidth = '8 in'; PageHeight = '5.6 in' }
    Add-VisioFrame $page 8 5.6
    foreach ($name in 'tiles', 'tiles centred', 'tiles stretched') {
        Add-Case (New-Box) $name (Get-FillCells $name)
        Add-Case (New-Box) "$name turned" ((Get-FillCells $name) + @{ Angle = '20 deg'; Height = '0.5 in' })
        Add-Case (New-Box) "$name mirrored" ((Get-FillCells $name) + @{ FlipX = 1 })
        $o = Get-Origin
        Add-Case ($page.DrawOval($o[0], $o[1], $o[0] + 1, $o[1] + 0.7)) "$name oval" (Get-FillCells $name)
        Add-Case (New-Box) "$name narrow" ((Get-FillCells $name) + @{ Width = '0.4 in' })
    }
    foreach ($size in 0, 2, 5) { Add-Case (New-Line 0 0.3 0.8 0.3) "end size $size" (Get-EndCells 'end' $size) }
    Add-Case (New-Line 0 0.05 0.6 0.35) 'end sloped' (Get-EndCells 'end' 4 '0.14 in')
    Add-Case (New-Line 0 0.05 0.6 0.35) 'end upright sloped' (Get-EndCells 'end upright' 4 '0.14 in')
    Add-Case (New-Line 0 0.3 0.8 0.3) 'end scaled' (Get-EndCells 'end scaled' 5)
    Add-Case (New-Line 0 0.3 0.8 0.3) 'end gone' (Get-EndCells 'gone end' 5)
    Add-Case (New-Box) 'fill gone' (Get-FillCells 'gone fill')
    $pages += $page

    $page = $document.Pages.Add()
    $page.Name = 'one to ten'
    $script:index = 0
    $script:scale = 10
    Set-Cells $page.PageSheet @{ PageScale = '1 in'; DrawingScale = '10 in'; PageWidth = '80 in'; PageHeight = '56 in' }
    Add-VisioFrame $page 8 5.6 10
    Add-Case (New-Line 0 0.3 1.1 0.3) 'bent at scale' (Get-LineCells 'bent')
    Add-Case (New-Line 0 0.3 1.1 0.3) 'bent scaled at scale' (Get-LineCells 'bent scaled')
    Add-Case (New-Box) 'tiles at scale' (Get-FillCells 'tiles')
    Add-Case (New-Box) 'tiles scaled at scale' (Get-FillCells 'tiles scaled')
    Add-Case (New-Line 0 0.3 0.8 0.3) 'end at scale' (Get-EndCells 'end' 5)
    Add-Case (New-Line 0 0.3 0.8 0.3) 'end scaled at scale' (Get-EndCells 'end scaled' 5)
    $pages += $page

    $page = $document.Pages.Add()
    $page.Name = 'sections'
    $script:index = 0
    $script:scale = 1
    Set-Cells $page.PageSheet @{ PageScale = '1 in'; DrawingScale = '1 in'; PageWidth = '8 in'; PageHeight = '5.6 in' }
    Add-VisioFrame $page 8 5.6
    # One section in two parts, with a gap between them.
    $gap = @(@($move, 0, 0.1), @($to, 0.5, 0.1), @($move, 0.6, 0.5), @($to, 1.1, 0.5))
    foreach ($name in 'bent', 'tiled', 'stretched', 'annotated') { Add-Case (New-Sections @(, $gap) -open) "$name gap" (Get-LineCells $name) }
    Add-Case (New-Sections @(, @(@($move, 0, 0.3), @($to, 0.4, 0.3), @($move, 0.7, 0.3), @($to, 1.1, 0.3))) -open) 'bent gap ahead' (Get-LineCells 'bent')
    $inset = Get-BoxRows 0.2 0.15 0.9 0.6
    $first = Get-BoxRows 0.1 0.1 0.45 0.4
    $second = Get-BoxRows 0.6 0.3 0.95 0.65
    foreach ($name in 'tiles', 'tiles centred', 'tiles stretched') {
        Add-Case (New-Sections @(, $inset)) "$name inset" (Get-FillCells $name)
        Add-Case (New-Sections @($first, $second)) "$name two sections" (Get-FillCells $name)
        $one = New-Sections @($first, $second)
        $one.CellsSRC(10, 0, 0).FormulaU = '1'
        Add-Case $one "$name one section filled" (Get-FillCells $name)
        Add-Case (New-Sections @(, @(@($move, 0.2, 0.2), @($arc, 0.9, 0.2, -0.3), @($to, 0.2, 0.2)))) "$name arc" (Get-FillCells $name)
        Add-Case (New-Sections @($first, $second)) "$name turned sections" ((Get-FillCells $name) + @{ Angle = '20 deg'; FlipX = 1 })
    }
    Add-Case (New-Sections @(, ($first + $second)) -open) 'bent closed parts' (Get-LineCells 'bent' '0.1 in')
    Add-Case (New-Sections @(, ($first + $second)) -open) 'tiled closed parts' (Get-LineCells 'tiled' '0.1 in')
    Add-Case (New-Sections @(, ($first + $second)) -open) 'stretched closed parts' (Get-LineCells 'stretched' '0.1 in')
    Add-Case (New-Sections @(, $gap) -open) 'end gap' (Get-EndCells 'end' 4)
    $hidden = New-Sections @($first, $second)
    $hidden.CellsSRC(10, 0, 2).FormulaU = '1'
    Add-Case $hidden 'tiles hidden section' (Get-FillCells 'tiles')
    $pages += $page
    foreach ($name in $gone) { $document.Masters.ItemU($name).Delete() }

    $names = 'lines', 'fills', 'scaled', 'sections'
    $images = @{}
    for ($i = 0; $i -lt $pages.Count; $i++) {
        $path = Join-Path $OutputDirectory ($names[$i] + '.png')
        Export-VisioPagePng $app $pages[$i] $path $ppi
        $images[$pages[$i].Name] = Read-VisioPng $path $ppi
    }
    foreach ($case in $script:cases) {
        $image = $images[$case.page]
        $x0 = 0.35 + 1.5 * ($case.index % 5); $y0 = 4.7 - [math]::Floor($case.index / 5)
        # From 0.2 in left of and 0.15 in below the origin, top row first.
        $rows = for ($r = 24; $r -ge 0; $r--) {
            $letters = for ($c = 0; $c -le 36; $c++) {
                $x = [int][math]::Floor((Get-VisioPixelX $image ($x0 - 0.2 + $c * $step)))
                $y = [int][math]::Floor((Get-VisioPixelY $image ($y0 - 0.15 + $r * $step)))
                $at = $y * $image.stride + 4 * $x
                $letter = '?'
                foreach ($entry in $palette.GetEnumerator()) {
                    $near = [math]::Abs($image.bytes[$at + 2] - $entry.Value[0]) + [math]::Abs($image.bytes[$at + 1] - $entry.Value[1]) + [math]::Abs($image.bytes[$at] - $entry.Value[2])
                    if ($near -le 6) { $letter = $entry.Key }
                }
                $letter
            }
            -join $letters
        }
        $case.origin = @([math]::Round($x0, 2), [math]::Round($y0, 2))
        $case.rows = @($rows) -join '/'
        $case.Remove('index')
    }
    $document.SaveAs((Join-Path $OutputDirectory 'custom-patterns.vsdx')) | Out-Null
    [ordered]@{ application = 'Microsoft Visio'; version = $app.Version; build = $app.Build; pixelsPerInch = $ppi; step = $step; palette = $palette; cases = $script:cases } |
        ConvertTo-Json -Depth 5 | Set-Content (Join-Path $OutputDirectory 'evidence.json') -Encoding utf8
} finally {
    if ($document) { $document.Saved = $true; $document.Close() }
    $app.Quit()
}
Write-Output $OutputDirectory
