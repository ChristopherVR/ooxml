# Native arrowhead setbacks on routed, curved and differently capped lines: own Visio instance,
# no attachment to an open document. Every case is a named shape with BeginArrow and EndArrow 13
# (size 6, 0.03 in line); its SVG export gives the trimmed line and the marker offsets.
# Output: evidence.json (cases) and arrow-paths.vsdx (the drawing the core test parses).
param([string]$OutputDirectory = (Join-Path $env:TEMP ('visio-arrow-paths-' + [guid]::NewGuid())))
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $OutputDirectory | Out-Null
$invariant = [cultureinfo]::InvariantCulture
$app = New-Object -ComObject Visio.InvisibleApp
$rows = @()
try {
    $document = $app.Documents.Add('')
    $page = $document.Pages.Item(1)
    function Format-Case($shape, [string]$name, [int]$cap) {
        $shape.NameU = $name
        foreach ($end in 'BeginArrow', 'EndArrow') { $shape.CellsU($end).FormulaU = '13' }
        foreach ($end in 'BeginArrowSize', 'EndArrowSize') { $shape.CellsU($end).FormulaU = '6' }
        $shape.CellsU('LineWeight').FormulaU = '0.03 in'
        $shape.CellsU('LineCap').FormulaU = [string]$cap
    }
    function Add-LineTo($shape, [string]$x, [string]$y) {
        $shape.AddRow(10, -2, 139) | Out-Null
        $row = $shape.RowCount(10) - 1
        $shape.CellsSRC(10, $row, 0).FormulaU = $x
        $shape.CellsSRC(10, $row, 1).FormulaU = $y
    }
    $cases = @()
    foreach ($cap in 0, 1, 2) {
        $s = $page.DrawLine(1, 1 + $cap, 3, 1 + $cap); Format-Case $s "line-cap$cap" $cap; $cases += $s
    }
    $s = $page.DrawLine(4, 1, 6, 1); Add-LineTo $s 'Width*1' '1 in'; Format-Case $s 'lineto' 0; $cases += $s
    $s = $page.DrawLine(4, 3, 6, 3); Add-LineTo $s 'Width*1' '1 in'; Format-Case $s 'lineto-cap2' 2; $cases += $s
    $s = $page.DrawLine(7, 1, 9, 1); Add-LineTo $s 'Width*1' '0.1 in'; Format-Case $s 'lineto-short' 0; $cases += $s
    $s = $page.DrawRectangle(7, 3, 9, 5); $s.DeleteRow(10, 5); $s.DeleteRow(10, 4)
    $s.CellsSRC(10, 0, 0).FormulaU = 'TRUE'; Format-Case $s 'lineto-2d' 0; $cases += $s
    foreach ($cap in 0, 2) {
        $s = $page.DrawArcByThreePoints(1, 6 + $cap, 3, 6 + $cap, 2, 6.6 + $cap); Format-Case $s "arc-cap$cap" $cap; $cases += $s
    }
    [double[]]$bezier = 4, 6, 4.5, 7, 5.5, 7, 6, 6
    $s = $page.DrawBezier($bezier, 3, 0); Format-Case $s 'bezier' 1; $cases += $s
    $a = $page.DrawRectangle(7, 6, 7.6, 6.6); $b = $page.DrawRectangle(9, 7.5, 9.6, 8.1)
    $a.AutoConnect($b, 0); $s = $page.Shapes.Item($page.Shapes.Count)
    $s.CellsU('ShapeRouteStyle').FormulaU = '0'; $s.CellsU('ConLineRouteExt').FormulaU = '2'
    Format-Case $s 'curved-connector' 0; $cases += $s
    $a = $page.DrawRectangle(1, 9, 1.6, 9.6); $b = $page.DrawRectangle(3, 10.5, 3.6, 11.1)
    $a.AutoConnect($b, 0); $s = $page.Shapes.Item($page.Shapes.Count)
    Format-Case $s 'routed-connector' 0; $cases += $s
    $s = $page.DrawLine(4, 9, 6, 9); $s.RowType(10, 2) = 193
    $s.CellsSRC(10, 2, 1).FormulaU = '1 in'; $s.CellsSRC(10, 2, 2).FormulaU = 'POLYLINE(1, 1, 1, 0)'
    Format-Case $s 'polyline' 0; $cases += $s
    [double[]]$spline = 7, 9, 7.5, 9.8, 8.5, 8.5, 9, 9.3
    $s = $page.DrawSpline($spline, 0.01, 0); Format-Case $s 'spline' 0; $cases += $s
    foreach ($shape in $cases) {
        $types = @(); for ($i = 0; $i -lt $shape.RowCount(10); $i++) { $types += $shape.RowType(10, $i) }
        $path = Join-Path $OutputDirectory ($shape.NameU + '.svg')
        $shape.Export($path)
        $xml = [regex]::Replace((Get-Content -LiteralPath $path -Raw), '\s+', ' ')
        $refs = [regex]::Matches($xml, 'refX="([^"]+)"') | ForEach-Object { [double]::Parse($_.Groups[1].Value, $invariant) }
        $rows += [ordered]@{
            name = $shape.NameU
            rowTypes = $types
            viewBoxHeight = [double]::Parse([regex]::Match($xml, 'viewBox="0 0 [^ ]+ ([^"]+)"').Groups[1].Value, $invariant)
            linePath = [regex]::Match($xml, '<path d="(M[^"]+)" class="st1"').Groups[1].Value.Trim()
            beginRefX = $refs[0]
            endRefX = $refs[1]
        }
    }
    $document.SaveAs((Join-Path $OutputDirectory 'arrow-paths.vsdx'))
    $page.Export((Join-Path $OutputDirectory 'page.png'))
    [ordered]@{ application = 'Microsoft Visio'; version = $app.Version; lineWidth = 0.03; arrow = 13; size = 6; cases = $rows } |
        ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $OutputDirectory 'evidence.json') -Encoding utf8
} finally {
    if ($document) { $document.Saved = $true; $document.Close() }
    $app.Quit()
}
Write-Output $OutputDirectory
