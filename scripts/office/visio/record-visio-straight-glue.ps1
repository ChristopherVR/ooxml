param([Parameter(Mandatory=$true)][string]$OutputDirectory)
# Where Visio ends a straight connector that is glued to a whole shape or group.
# One page per case. `straight-glue-native.vsdx` is the drawing before, `straight-glue-native.json` the ends
# of the connector after its begin (a rectangle, a group, or nothing) has moved to each place. Pass a fresh directory.
$ErrorActionPreference = 'Stop'
$directory = (New-Item -ItemType Directory -Path $OutputDirectory).FullName
$app = New-Object -ComObject Visio.InvisibleApp
$app.AlertResponse = 7
# Around the target, whose middle is near (5.75, 5.5), and then over it.
$places = @(@(1.5, 2), @(9.5, 3.1), @(10, 5.7), @(7.4, 9), @(4.2, 9.3), @(1.5, 5.5), @(5.75, 5.7), @(5.5, 5.4), @(4.8, 5.5))
$cases = [System.Collections.Generic.List[object]]::new()
function New-Group($page, $shapes) {
    $selection = $page.CreateSelection(0, 256)
    foreach ($shape in $shapes) { $selection.Select($shape, 2) }
    $selection.Group()
}
function Hide-Paint($shape) { $shape.CellsU('LinePattern').FormulaU = '0'; $shape.CellsU('FillPattern').FormulaU = '0' }
# A rectangle of the group's own, from one share of its size to another.
function Add-Outline($group, $from, $to) {
    $null = $group.AddSection(10); $null = $group.AddRow(10, 0, 137)
    $corners = @(@($from, $from), @($to, $from), @($to, $to), @($from, $to), @($from, $from))
    for ($i = 1; $i -le 5; $i++) {
        $null = $group.AddRow(10, $i, $(if ($i -eq 1) { 138 } else { 139 }))
        $group.CellsU("Geometry1.X$i").FormulaU = "Width*$($corners[$i - 1][0])"
        $group.CellsU("Geometry1.Y$i").FormulaU = "Height*$($corners[$i - 1][1])"
    }
}
# A 2 x 2 picture of one color, so that no picture of anybody is needed.
$picture = Join-Path $directory 'dot.bmp'
[IO.File]::WriteAllBytes($picture, [byte[]](0x42,0x4D,70,0,0,0,0,0,0,0,54,0,0,0,40,0,0,0,2,0,0,0,2,0,0,0,1,0,24,0,0,0,0,0,16,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,50,50,200,50,50,200,0,0,50,50,200,50,50,200,0,0))
try {
    $doc = $app.Documents.Add('')
    try {
        $box = $doc.Masters.Add(); $box.Name = 'Box'; $null = $box.DrawRectangle(0, 0, 1.5, 1)
        $pair = $doc.Masters.Add(); $pair.Name = 'Pair'
        $selection = $pair.CreateSelection(0, 256)
        foreach ($shape in @($pair.DrawOval(0, 0, 0.6, 1), $pair.DrawRectangle(1.2, 0.3, 1.5, 0.8))) { $selection.Select($shape, 2) }
        $null = $selection.Group()
        $first = $true
        function Add-Case($name, $build, $from = 'shape') {
            if ($script:first) { $page = $doc.Pages.Item(1); $script:first = $false } else { $page = $doc.Pages.Add() }
            $page.NameU = $name
            $begin = $null
            if ($from -eq 'shape') { $begin = $page.DrawRectangle(1, 1.5, 2, 2.5) }
            if ($from -eq 'group') { $begin = New-Group $page @($page.DrawRectangle(1, 1.5, 1.3, 2.5), $page.DrawOval(1.6, 1.5, 2, 2.3)) }
            $target = & $build $page
            $line = $page.Drop($app.ConnectorToolDataObject, 3, 4)
            $line.CellsU('ShapeRouteStyle').FormulaU = '16'
            if ($begin) { $line.CellsU('BeginX').GlueTo($begin.CellsU('PinX')) }
            else { $line.CellsU('BeginX').ResultIU = 1.5; $line.CellsU('BeginY').ResultIU = 2.0 }
            $line.CellsU('EndX').GlueTo($target.CellsU('PinX'))
            $script:cases.Add([pscustomobject]@{ name = $name; pageId = $page.ID; line = $line.ID; begin = if ($begin) { $begin.ID } else { 0 }; target = $target.ID; ends = $null })
        }
        Add-Case 'rectangle' { param($p) $p.DrawRectangle(5, 5, 6.5, 6) }
        Add-Case 'oval' { param($p) $p.DrawOval(5, 5, 6.5, 6) }
        Add-Case 'triangle' { param($p) $p.DrawPolyline([double[]]@(5, 5, 6.5, 5, 5.5, 6, 5, 5), 0) }
        Add-Case 'rounded rectangle' { param($p) $s = $p.DrawRectangle(5, 5, 6.5, 6); $s.CellsU('Rounding').FormulaU = '0.4 in'; $s }
        Add-Case 'notch' { param($p) $p.DrawPolyline([double[]]@(5, 5, 6.5, 5, 6.5, 6, 6.2, 6, 6.2, 5.3, 5.3, 5.3, 5.3, 6, 5, 6, 5, 5), 0) }
        Add-Case 'shape without paint' { param($p) $s = $p.DrawRectangle(5, 5, 6.5, 6); Hide-Paint $s; $s }
        Add-Case 'free begin' { param($p) $p.DrawRectangle(5, 5, 6.5, 6) } 'free'
        Add-Case 'background and oval' { param($p) New-Group $p @($p.DrawRectangle(5, 5, 6.5, 6), $p.DrawOval(5.5, 5.2, 6, 5.8)) }
        Add-Case 'turned group' { param($p) $g = New-Group $p @($p.DrawRectangle(5, 5, 6.5, 6), $p.DrawOval(5.5, 5.2, 6, 5.8)); $g.CellsU('Angle').FormulaU = '25 deg'; $g }
        Add-Case 'flipped group' { param($p) $g = New-Group $p @($p.DrawPolyline([double[]]@(5, 5, 6.5, 5, 5.5, 6, 5, 5), 0), $p.DrawRectangle(5, 5, 5.1, 5.1)); $g.CellsU('FlipX').FormulaU = 'TRUE'; $g.CellsU('Angle').FormulaU = '0.5 rad'; $g }
        Add-Case 'nested group' { param($p) $g = New-Group $p @($p.DrawRectangle(5, 5, 6, 6), $p.DrawOval(5.2, 5.2, 5.8, 5.8)); New-Group $p @($g, $p.DrawRectangle(6.2, 5.2, 6.5, 5.8)) }
        Add-Case 'member in the middle' { param($p) New-Group $p @($p.DrawRectangle(5, 4.5, 5.2, 4.7), $p.DrawRectangle(5.5, 5.3, 6, 5.7), $p.DrawRectangle(6.3, 6.3, 6.5, 6.5)) }
        Add-Case 'gap' { param($p) New-Group $p @($p.DrawRectangle(5, 5, 5.5, 5.5), $p.DrawRectangle(6, 5.5, 6.5, 6)) }
        Add-Case 'gap side by side' { param($p) New-Group $p @($p.DrawRectangle(5, 5, 5.4, 6), $p.DrawRectangle(6.1, 5, 6.5, 6)) }
        Add-Case 'gap and free begin' { param($p) New-Group $p @($p.DrawRectangle(5, 5, 5.4, 6), $p.DrawRectangle(6.1, 5, 6.5, 6)) } 'free'
        Add-Case 'member on the far side' { param($p) New-Group $p @($p.DrawOval(5, 5, 5.5, 6), $p.DrawRectangle(6.4, 5.9, 6.5, 6)) } 'free'
        Add-Case 'two groups' { param($p) New-Group $p @($p.DrawOval(5, 5, 5.9, 6), $p.DrawRectangle(6.4, 5.2, 6.5, 6)) } 'group'
        Add-Case 'stencil member' { param($p) New-Group $p @($p.Drop($box, 5.75, 5.5), $p.DrawRectangle(5.1, 5.1, 5.3, 5.3)) }
        Add-Case 'stencil group' { param($p) $p.Drop($pair, 5.75, 5.5) }
        Add-Case 'stencil group in a group' { param($p) New-Group $p @($p.Drop($pair, 5.75, 5.5), $p.DrawRectangle(5, 5, 5.1, 5.1)) }
        Add-Case 'group with an outline' { param($p) $g = New-Group $p @($p.DrawRectangle(5.5, 5.2, 6, 5.8), $p.DrawRectangle(5, 5, 5.1, 5.1), $p.DrawRectangle(6.4, 5.9, 6.5, 6)); Add-Outline $g 0.1 0.9; $g }
        Add-Case 'outline without paint' { param($p) $g = New-Group $p @($p.DrawRectangle(5.5, 5.2, 6, 5.8), $p.DrawRectangle(5, 5, 5.1, 5.1), $p.DrawRectangle(6.4, 5.9, 6.5, 6)); Add-Outline $g 0.1 0.9; Hide-Paint $g; $g }
        Add-Case 'members without paint' { param($p) $a = $p.DrawRectangle(5, 5, 6.5, 6); Hide-Paint $a; $b = $p.DrawRectangle(5.1, 5.1, 6.4, 5.9); $b.CellsU('Geometry1.NoShow').FormulaU = 'TRUE'; $c = $p.DrawRectangle(5.2, 5.1, 6.3, 5.9); $c.CellsU('Geometry1.NoFill').FormulaU = 'TRUE'; $c.CellsU('LinePattern').FormulaU = '0'; $d = $p.DrawRectangle(5.3, 5.1, 6.2, 5.9); $d.Style = 'Text Only'; New-Group $p @($a, $b, $c, $d, $p.DrawOval(5.5, 5.2, 6, 5.8)) }
        Add-Case 'member with only a line' { param($p) $a = $p.DrawRectangle(5, 5, 6.5, 6); $a.CellsU('FillPattern').FormulaU = '0'; New-Group $p @($a, $p.DrawOval(5.5, 5.2, 6, 5.8)) }
        Add-Case 'member with only a fill' { param($p) $a = $p.DrawRectangle(5, 5, 6.5, 6); $a.CellsU('LinePattern').FormulaU = '0'; New-Group $p @($a, $p.DrawOval(5.5, 5.2, 6, 5.8)) }
        Add-Case 'member on a hidden layer' { param($p) $a = $p.DrawRectangle(5, 5, 6.5, 6); $layer = $p.Layers.Add('Hidden'); $layer.Add($a, 0); $layer.CellsC(4).FormulaU = '0'; New-Group $p @($a, $p.DrawOval(5.5, 5.2, 6, 5.8)) }
        Add-Case 'spline member' { param($p) New-Group $p @($p.DrawSpline([double[]]@(5, 5.2, 5.4, 5.9, 5.9, 5.1, 6.5, 5.8), 0, 0), $p.DrawRectangle(5, 5, 5.1, 5.1), $p.DrawRectangle(6.4, 5.9, 6.5, 6)) }
        Add-Case 'line members' { param($p) New-Group $p @($p.DrawLine(5, 5, 6.5, 5.1), $p.DrawLine(5, 6, 6.5, 5.9)) }
        Add-Case 'connector member' { param($p) $q = $p.Drop($app.ConnectorToolDataObject, 3, 4); $q.CellsU('ShapeRouteStyle').FormulaU = '16'; $q.CellsU('BeginX').ResultIU = 5.2; $q.CellsU('BeginY').ResultIU = 5.1; $q.CellsU('EndX').ResultIU = 6.4; $q.CellsU('EndY').ResultIU = 5.2; New-Group $p @($q, $p.DrawRectangle(5, 5, 5.1, 5.1), $p.DrawRectangle(6.4, 5.9, 6.5, 6)) }
        Add-Case 'picture member' { param($p) $q = $p.Import($picture); $q.CellsU('Width').ResultIU = 1.0; $q.CellsU('Height').ResultIU = 0.8; $q.SetCenter(5.75, 5.5); New-Group $p @($q, $p.DrawRectangle(5, 5, 5.1, 5.1), $p.DrawRectangle(6.4, 5.9, 6.5, 6)) }
        Add-Case 'glued to a member' { param($p) $a = $p.DrawOval(5, 5, 6.5, 6); $null = New-Group $p @($a, $p.DrawRectangle(4, 4, 4.2, 4.2)); $a }
        $doc.Creator = 'Test User'
        $doc.SaveAs((Join-Path $directory 'straight-glue-native.vsdx')) | Out-Null
        foreach ($case in $cases) {
            $page = $doc.Pages.ItemFromID($case.pageId)
            $line = $page.Shapes.ItemFromID($case.line)
            $case.ends = @(foreach ($place in $places) {
                if ($case.begin) { $page.Shapes.ItemFromID($case.begin).SetCenter([double]$place[0], [double]$place[1]) }
                else { $line.CellsU('BeginX').ResultIU = [double]$place[0]; $line.CellsU('BeginY').ResultIU = [double]$place[1] }
                ,@(foreach ($name in @('BeginX', 'BeginY', 'EndX', 'EndY')) { $line.CellsU($name).ResultIU })
            })
        }
    } finally { $doc.Saved = $true; $doc.Close() }
    [ordered]@{ application = 'Microsoft Visio'; version = $app.Version; build = $app.Build; places = $places; cases = $cases } |
        ConvertTo-Json -Depth 6 -Compress | Set-Content -LiteralPath (Join-Path $directory 'straight-glue-native.json') -Encoding utf8
} finally { $app.Quit(); Remove-Item -LiteralPath $picture }
