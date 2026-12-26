# Which geometry gets arrowheads, and how large they are: the ink box of each shape in a PNG export.
# Uses an invisible Visio instance of its own.
param([string]$OutputDirectory = (Join-Path $env:TEMP ('visio-arrow-sizes-' + [guid]::NewGuid())))
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'visio-native-pixels.ps1')
New-Item -ItemType Directory -Force $OutputDirectory | Out-Null
$OutputDirectory = (Resolve-Path $OutputDirectory).Path
$ppi = 600
$app = New-Object -ComObject Visio.InvisibleApp
try {
    $app.AlertResponse = 7
    $document = $app.Documents.Add('')
    $page = $document.Pages.Item(1)
    $script:cases = @()

    function Set-Cells($shape, $cells) {
        foreach ($cell in $cells.GetEnumerator()) { $shape.CellsU($cell.Key).FormulaForceU = [string]$cell.Value }
    }
    function Add-Case($shape, [string]$name, $cells) {
        Set-Cells $shape (@{ LineWeight = '0.01 in' } + $cells)
        $shape.NameU = $name
        $index = $script:cases.Count
        # Cells of 1.5 by 1 in, five to a row, from the top left.
        $script:cases += [ordered]@{ page = $page.Name; name = $name; column = $index % 5; row = [math]::Floor($index / 5) }
    }
    function Get-Origin { $i = $script:cases.Count; , @((0.6 + 1.5 * ($i % 5)), (7.4 - [math]::Floor($i / 5))) }
    # Replace the geometry of a new line by rows of (tag, x, y[, bow]) in inches.
    function New-Path($rows, [bool]$fill) {
        $o = Get-Origin
        $shape = $page.DrawLine($o[0], $o[1], $o[0] + 0.8, $o[1])
        $shape.DeleteSection(10)
        $shape.AddSection(10) | Out-Null
        $shape.AddRow(10, 0, 137) | Out-Null
        for ($r = 0; $r -lt $rows.Count; $r++) {
            $shape.AddRow(10, $r + 1, $rows[$r][0]) | Out-Null
            for ($c = 1; $c -lt $rows[$r].Count; $c++) { $shape.CellsSRC(10, $r + 1, $c - 1).FormulaForceU = "$($rows[$r][$c]) in" }
        }
        $shape.CellsSRC(10, 0, 0).FormulaU = if ($fill) { '0' } else { '1' }
        $shape
    }
    function New-Line([double]$length) { $o = Get-Origin; $page.DrawLine($o[0], $o[1], $o[0] + $length, $o[1]) }
    $move = 138; $line = 139; $arc = 140

    $page.Name = 'unit scale'
    Set-Cells $page.PageSheet @{ PageWidth = '8 in'; PageHeight = '8 in' }
    Add-VisioFrame $page 8 8
    foreach ($code in 2, 4, 5, 6, 13) {
        Add-Case (New-Line 0.8) "long $code" @{ BeginArrow = $code; EndArrow = $code }
    }
    foreach ($code in 2, 4, 5, 6, 13) {
        Add-Case (New-Line 0.03) "short begin $code" @{ BeginArrow = $code; EndArrow = 0 }
    }
    foreach ($code in 2, 4, 5, 6, 13) {
        $length = if ($code -eq 2) { 0.06 } else { 0.12 }
        Add-Case (New-Line $length) "overlap $code" @{ BeginArrow = $code; EndArrow = $code }
    }
    $both = @{ BeginArrow = '4'; EndArrow = '4' }
    Add-Case (New-Path @(@($move, 0, 0), @($line, 0.8, 0), @($move, 0.8, 0)) $false) 'move after the end' $both
    Add-Case (New-Path @(@($move, 0, 0), @($move, 0, 0), @($line, 0.8, 0)) $false) 'move before the start' $both
    Add-Case (New-Path @(@($move, 0, 0), @($line, 0.8, 0)) $true) 'fillable line' $both
    Add-Case (New-Path @(@($move, 0, 0), @($line, 0.8, 0), @($line, 0.8, 0.4), @($line, 0, 0)) $true) 'fillable outline' $both
    Add-Case (New-Path @(@($move, 0, 0), @($line, 0.8, 0), @($line, 0.8, 0.4), @($line, 0, 0)) $false) 'closed line' $both
    Add-Case (New-Path @(@($move, 0, 0), @($line, 0.8, 0)) $true) 'fillable without a pattern' ($both + @{ FillPattern = '0' })
    $o = Get-Origin
    $oval = $page.DrawOval($o[0], $o[1] - 0.2, $o[0] + 0.8, $o[1] + 0.2)
    Add-Case $oval 'ellipse' ($both + @{ 'Geometry1.NoFill' = '1' })
    $o = Get-Origin
    $oval = $page.DrawOval($o[0], $o[1] - 0.2, $o[0] + 0.8, $o[1] + 0.2)
    Add-Case $oval 'fillable ellipse' $both
    $unit = Join-Path $OutputDirectory 'unit.png'
    Export-VisioPagePng $app $page $unit $ppi

    $first = $page
    $page = $document.Pages.Add()
    $page.Name = 'one to ten'
    Set-Cells $page.PageSheet @{ PageScale = '1 in'; DrawingScale = '10 in'; PageWidth = '80 in'; PageHeight = '80 in' }
    Add-VisioFrame $page 8 8 10
    $scaled = $page.DrawLine(6, 74, 14, 74)
    Set-Cells $scaled ($both + @{ LineWeight = '0.01 in' })
    $scaled.NameU = 'scaled 4'
    $ten = Join-Path $OutputDirectory 'ten.png'
    Export-VisioPagePng $app $page $ten $ppi
    $script:cases += [ordered]@{ page = $page.Name; name = 'scaled 4'; column = 0; row = 0 }

    $images = @{ $first.Name = (Read-VisioPng $unit $ppi); $page.Name = (Read-VisioPng $ten $ppi) }
    foreach ($case in $script:cases) {
        $image = $images[$case.page]
        $x0 = 0.6 + 1.5 * $case.column; $y0 = 7.4 - $case.row
        $left = [int](Get-VisioPixelX $image ($x0 - 0.45)); $right = [int](Get-VisioPixelX $image ($x0 + 1))
        $top = [int](Get-VisioPixelY $image ($y0 + 0.49)); $bottom = [int](Get-VisioPixelY $image ($y0 - 0.49))
        $box = @([int]::MaxValue, [int]::MaxValue, -1, -1)
        for ($y = $top; $y -lt $bottom; $y++) {
            $i = $y * $image.stride + 4 * $left + 2
            for ($x = $left; $x -lt $right; $x++, ($i += 4)) {
                if ($image.bytes[$i] -ge 128) { continue }
                if ($x -lt $box[0]) { $box[0] = $x }; if ($x -gt $box[2]) { $box[2] = $x }
                if ($y -lt $box[1]) { $box[1] = $y }; if ($y -gt $box[3]) { $box[3] = $y }
            }
        }
        # Relative to the start of the line, in paper inches: left, bottom, right, top.
        $ox = Get-VisioPixelX $image $x0; $oy = Get-VisioPixelY $image $y0
        $case.ink = @(($box[0] - $ox), ($oy - $box[3] - 1), ($box[2] + 1 - $ox), ($oy - $box[1])) | ForEach-Object { [math]::Round($_ / $ppi, 4) }
        $case.Remove('column'); $case.Remove('row')
    }
    $document.SaveAs((Join-Path $OutputDirectory 'arrow-sizes.vsdx')) | Out-Null
    [ordered]@{ application = 'Microsoft Visio'; version = $app.Version; build = $app.Build; pixelsPerInch = $ppi; cases = $script:cases } |
        ConvertTo-Json -Depth 5 | Set-Content (Join-Path $OutputDirectory 'evidence.json') -Encoding utf8
} finally {
    if ($document) { $document.Saved = $true; $document.Close() }
    $app.Quit()
}
Write-Output $OutputDirectory
