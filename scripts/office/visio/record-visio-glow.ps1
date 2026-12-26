# Opacity across the edge of glowing and soft-edged shapes in PNG exports at two resolutions.
# Uses an invisible Visio instance of its own.
param([string]$OutputDirectory = (Join-Path $env:TEMP ('visio-glow-' + [guid]::NewGuid())))
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'visio-native-pixels.ps1')
New-Item -ItemType Directory -Force $OutputDirectory | Out-Null
$OutputDirectory = (Resolve-Path $OutputDirectory).Path
$app = New-Object -ComObject Visio.InvisibleApp
$cases = @()
try {
    $app.AlertResponse = 7
    $document = $app.Documents.Add('')
    function Set-Cells($shape, $cells) {
        foreach ($cell in $cells.GetEnumerator()) { $shape.CellsU($cell.Key).FormulaForceU = [string]$cell.Value }
    }
    # Each shape's edge is measured downwards from its bottom edge, at its middle.
    $shapes = [ordered]@{
        fill    = @{ y = 6.4; half = 0; cells = @{ FillForegnd = 'RGB(255,255,255)'; LinePattern = '0' } }
        outline = @{ y = 4.0; half = 0.025; cells = @{ FillPattern = '0'; LineWeight = '0.05 in' } }
        line    = @{ y = 1.8; half = 0.01; cells = @{ LineWeight = '0.02 in' } }
    }
    $pages = @(
        @{ name = 'glow'; sizes = 2, 5, 8, 18, 40; effect = 'glow'; transparency = 0 },
        @{ name = 'see-through glow'; sizes = 2, 5, 8, 18, 40; effect = 'glow'; transparency = 60 },
        @{ name = 'soft edges'; sizes = 1, 2.5, 5, 10, 25; effect = 'soft'; transparency = 0 })
    foreach ($entry in $pages) {
        $page = if ($entry.name -eq 'glow') { $document.Pages.Item(1) } else { $document.Pages.Add() }
        $page.Name = $entry.name
        Set-Cells $page.PageSheet @{ PageWidth = '10 in'; PageHeight = '8 in' }
        Add-VisioFrame $page 10 8
        $measured = @()
        for ($i = 0; $i -lt $entry.sizes.Count; $i++) {
            $size = $entry.sizes[$i]; $x = 0.5 + 2 * $i
            foreach ($kind in $shapes.Keys) {
                $spec = $shapes[$kind]
                if ($entry.effect -eq 'soft' -and $kind -ne 'fill') { continue }
                $shape = if ($kind -eq 'line') { $page.DrawLine($x, $spec.y, $x + 1, $spec.y) }
                    elseif ($entry.effect -eq 'glow') { $page.DrawRectangle($x, $spec.y, $x + 1, $spec.y + 1) }
                    else { $page.DrawRectangle($x - 0.3, $spec.y - 1, $x + 1.3, $spec.y + 1) }
                Set-Cells $shape $spec.cells
                if ($entry.effect -eq 'glow') {
                    Set-Cells $shape @{ GlowSize = "$size pt"; GlowColor = 'RGB(255,0,0)'; GlowColorTrans = "$($entry.transparency)%" }
                } else { Set-Cells $shape @{ FillForegnd = 'RGB(0,0,0)'; SoftEdgesSize = "$size pt" } }
                $shape.NameU = "$($entry.effect) $kind $size"
                $measured += @{ name = $shape.NameU; kind = $kind; size = $size; x = $x + 0.5; edge = $spec.y - $spec.half - $(if ($entry.effect -eq 'soft') { 1 } else { 0 }) }
            }
        }
        foreach ($ppi in 300, 600) {
            $path = Join-Path $OutputDirectory "$($entry.name)-$ppi.png"
            Export-VisioPagePng $app $page $path $ppi
            $image = Read-VisioPng $path $ppi
            foreach ($m in $measured) {
                $column = [int](Get-VisioPixelX $image $m.x)
                $row = { param($r) 1 - $image.bytes[$r * $image.stride + 4 * $column + 1] / 255 }
                $edge = Get-VisioPixelY $image $m.edge
                # Glow is read outwards (down) from the edge, soft edges inwards (up).
                $direction = if ($entry.effect -eq 'glow') { 1 } else { -1 }
                $opacity = foreach ($share in 0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8, 0.9, 1, 1.2) {
                    $at = $edge + $direction * $share * $m.size / 72 * $ppi - 0.5
                    $low = [math]::Floor($at); $part = $at - $low
                    [math]::Round((& $row $low) * (1 - $part) + (& $row ($low + 1)) * $part, 3)
                }
                $cases += [ordered]@{ page = $entry.name; name = $m.name; size = $m.size; transparency = $entry.transparency
                    pixelsPerInch = $ppi; opacity = $opacity }
            }
        }
    }
    $document.SaveAs((Join-Path $OutputDirectory 'glow.vsdx')) | Out-Null
    [ordered]@{ application = 'Microsoft Visio'; version = $app.Version; build = $app.Build
        shares = 0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8, 0.9, 1, 1.2; cases = $cases } |
        ConvertTo-Json -Depth 5 | Set-Content (Join-Path $OutputDirectory 'evidence.json') -Encoding utf8
} finally {
    if ($document) { $document.Saved = $true; $document.Close() }
    $app.Quit()
}
Write-Output $OutputDirectory
