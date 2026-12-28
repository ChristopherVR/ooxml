param([Parameter(Mandatory=$true)][string]$OutputDirectory)
# Two edits with a limit of their own: a resize by a side or corner of a shape whose width, height or both are
# held by BOUND, and the deletion of a group while a connector is glued to a shape inside it. Eight
# directions share a page, each deleted group has one of its own. `edit-limits-native.vsdx` is the drawing before, `edit-limits-native.json` what
# Shape.Resize and Shape.Delete left. Pass a fresh directory.
$ErrorActionPreference = 'Stop'
$directory = (New-Item -ItemType Directory -Path $OutputDirectory).FullName
$app = New-Object -ComObject Visio.InvisibleApp
$app.AlertResponse = 7
$resizes = [System.Collections.Generic.List[object]]::new()
$deletes = [System.Collections.Generic.List[object]]::new()
$names = 'PinX', 'PinY', 'Width', 'Height', 'LocPinX', 'LocPinY'
function Read-Cells($shape) { $cells = [ordered]@{}; foreach ($name in $names) { $cells[$name] = $shape.CellsU($name).ResultIU }; $cells }
function Read-Line($page, $line) {
    [ordered]@{
        ends = @(foreach ($name in 'BeginX', 'BeginY', 'EndX', 'EndY') { $line.CellsU($name).ResultIU })
        formulas = @(foreach ($name in 'BeginX', 'BeginY', 'EndX', 'EndY') { $line.CellsU($name).FormulaU })
        connects = @(foreach ($connect in $line.Connects) { [ordered]@{ from = $connect.FromCell.Name; to = $connect.ToSheet.ID } })
    }
}
# VisResizeDirection
$directions = [ordered]@{ E = 0; NE = 1; N = 2; NW = 3; W = 4; SW = 5; S = 6; SE = 7 }
$limits = [ordered]@{
    width = @{ Width = 'BOUND(2 in,0,FALSE,1 in,2.2 in)' }
    height = @{ Height = 'BOUND(1 in,0,FALSE,0.5 in,1.1 in)' }
    both = @{ Width = 'BOUND(2 in,0,FALSE,1 in,2.2 in)'; Height = 'BOUND(1 in,0,FALSE,0.5 in,1.1 in)' }
}
try {
    $doc = $app.Documents.Add('')
    try {
        $script:page = $doc.Pages.Item(1); $script:used = $false
        function New-Page($name) { if ($script:used) { $script:page = $doc.Pages.Add() }; $script:used = $true; $script:page.NameU = $name; $script:page }
        foreach ($limit in $limits.Keys) {
            foreach ($placing in 'level', 'turned', 'flipped', 'off-center', 'group') {
                $page = New-Page "$limit $placing"
                foreach ($direction in $directions.Keys) {
                    $shape = $page.DrawRectangle(2, 2.5, 4, 3.5)
                    if ($placing -eq 'group') {
                        $inner = $page.DrawOval(2.5, 2.75, 3.5, 3.25)
                        $selection = $page.CreateSelection(0, 256); $selection.Select($shape, 2); $selection.Select($inner, 2); $shape = $selection.Group()
                    }
                    if ($placing -eq 'off-center') {
                        $shape.CellsU('LocPinX').FormulaU = 'Width*0.25'; $shape.CellsU('LocPinY').FormulaU = 'Height*0.75'
                    }
                    if ($placing -ne 'level') { $shape.CellsU('Angle').FormulaU = '25 deg' }
                    if ($placing -eq 'flipped') { $shape.CellsU('FlipX').FormulaU = 'TRUE' }
                    foreach ($name in $limits[$limit].Keys) { $shape.CellsU($name).FormulaU = $limits[$limit][$name] }
                    $resizes.Add([ordered]@{ limit = $limit; placing = $placing; direction = $direction; pageId = $page.ID; shapeId = $shape.ID; before = Read-Cells $shape })
                }
            }
        }
        foreach ($glue in 'position', 'point', 'whole') {
            foreach ($depth in 'member', 'nested member') {
                foreach ($other in 'free', 'glued', 'same group') {
                    $page = New-Page "$glue $depth $other"
                    $member = $page.DrawRectangle(5, 5, 6, 6); $next = $page.DrawRectangle(6.5, 6.5, 7, 7); $loose = $page.DrawRectangle(1, 1, 2, 2)
                    $null = $member.AddRow(7, 0, 153); $member.CellsU('Connections.X1').FormulaU = 'Width*0'; $member.CellsU('Connections.Y1').FormulaU = 'Height*0.5'
                    $selection = $page.CreateSelection(0, 256); $selection.Select($member, 2); $selection.Select($next, 2); $group = $selection.Group()
                    if ($depth -eq 'nested member') {
                        $far = $page.DrawRectangle(7.5, 5, 8, 5.5)
                        $selection = $page.CreateSelection(0, 256); $selection.Select($group, 2); $selection.Select($far, 2); $group = $selection.Group()
                    }
                    $line = $page.Drop($app.ConnectorToolDataObject, 3, 4)
                    $line.CellsU('EndX').ResultIU = 3; $line.CellsU('EndY').ResultIU = 4
                    if ($glue -eq 'position') { $line.CellsU('BeginX').GlueToPos($member, 0.25, 0.75) }
                    if ($glue -eq 'point') { $line.CellsU('BeginX').GlueTo($member.CellsU('Connections.X1')) }
                    if ($glue -eq 'whole') { $line.CellsU('BeginX').GlueTo($member.CellsU('PinX')) }
                    if ($other -eq 'glued') { $line.CellsU('EndX').GlueTo($loose.CellsU('PinX')) }
                    if ($other -eq 'same group') { $line.CellsU('EndX').GlueToPos($next, 0.5, 1) }
                    $deletes.Add([ordered]@{ name = $page.NameU; pageId = $page.ID; group = $group.ID; line = $line.ID; before = Read-Line $page $line })
                }
            }
        }
        $doc.Creator = 'Test User'
        $doc.SaveAs((Join-Path $directory 'edit-limits-native.vsdx')) | Out-Null
        foreach ($case in $resizes) {
            $shape = $doc.Pages.ItemFromID($case.pageId).Shapes.ItemFromID($case.shapeId)
            $shape.Resize($directions[$case.direction], 0.35, 65)
            $case.after = Read-Cells $shape
        }
        foreach ($case in $deletes) {
            $page = $doc.Pages.ItemFromID($case.pageId)
            $page.Shapes.ItemFromID($case.group).Delete()
            $case.after = Read-Line $page ($page.Shapes.ItemFromID($case.line))
        }
    } finally { $doc.Saved = $true; $doc.Close() }
    [ordered]@{ application = 'Microsoft Visio'; version = $app.Version; build = $app.Build; distance = 0.35; resizes = $resizes; deletes = $deletes } |
        ConvertTo-Json -Depth 7 -Compress | Set-Content -LiteralPath (Join-Path $directory 'edit-limits-native.json') -Encoding utf8
} finally { $app.Quit() }
