param([Parameter(Mandatory=$true)][string]$OutputDirectory)
# What Visio does with the glue of a connector when it, or what it is glued to, is grouped or let go.
# One page per case. `group-glue-native.vsdx` is the drawing before, `group-glue-native.json` the
# connector and its Connect rows before and after, and once more when the shapes at its ends have moved, or shape 2 is deleted. Pass a fresh directory.
$ErrorActionPreference = 'Stop'
$directory = (New-Item -ItemType Directory -Path $OutputDirectory).FullName
$app = New-Object -ComObject Visio.InvisibleApp
$app.AlertResponse = 7
$names = @('BeginX','EndX','BegTrigger','EndTrigger')
function Read-Line($page, $id) {
    $line = $page.Shapes.ItemFromID($id)
    $cells = [ordered]@{}
    foreach ($name in $names) {
        $cell = $line.CellsU($name)
        $cells[$name] = [ordered]@{ value = $cell.ResultIU; formula = $cell.FormulaU }
    }
    $parent = $line.ContainingShape
    # The ends on the page, whatever group the line is in.
    $ends = foreach ($end in @('Begin','End')) {
        $x = $line.CellsU("${end}X").ResultIU; $y = $line.CellsU("${end}Y").ResultIU
        if ($parent.Type -eq 2) {
            $px = 0.0; $py = 0.0
            $parent.XYToPage($x, $y, [ref]$px, [ref]$py)
            $px; $py
        } else { $x; $y }
    }
    [ordered]@{
        parent = if ($parent.Type -eq 2) { $parent.ID } else { 0 }
        ends = @($ends)
        cells = $cells
        connects = @(foreach ($row in $line.Connects) {
            [ordered]@{ from = $row.FromCell.Name; to = $row.ToSheet.ID; cell = $row.ToCell.Name; part = $row.ToPart }
        })
    }
}
function New-Group($page, $shapes) {
    $selection = $page.CreateSelection(0, 256)
    foreach ($shape in $shapes) { $selection.Select($shape, 2) }
    $selection.Group()
}
$cases = [System.Collections.Generic.List[object]]::new()
try {
    $doc = $app.Documents.Add('')
    try {
        $first = $true
        function Add-Case($name, $operation, $route, $build) {
            if ($script:first) { $page = $doc.Pages.Item(1); $script:first = $false } else { $page = $doc.Pages.Add() }
            $page.NameU = "$name $operation $route"
            $a = $page.DrawRectangle(1, 2, 2, 3)
            $b = $page.DrawRectangle(5, 5, 6, 6)
            $c = $page.DrawRectangle(3, 7, 4, 8)
            if ($route -eq 'drawn') { $line = $page.DrawLine(2, 2.5, 5, 5.5) } else {
                $line = $page.Drop($app.ConnectorToolDataObject, 3, 4)
                $line.CellsU('BeginX').ResultIU = 2; $line.CellsU('BeginY').ResultIU = 2.5
                $line.CellsU('EndX').ResultIU = 5; $line.CellsU('EndY').ResultIU = 5.5
                if ($route -eq 'straight') { $line.CellsU('ShapeRouteStyle').FormulaU = '16' }
            }
            $members = & $build $page $a $b $c $line
            $script:cases.Add([pscustomobject]@{
                name = $name; operation = $operation; route = $route; pageId = $page.ID; line = $line.ID
                shapes = @($a.ID, $b.ID, $c.ID); targets = @($members | ForEach-Object ID); before = $null; after = $null; moved = $null; followed = $null; deleted = $null; deletedInGroup = $null })
        }
        $glue = {
            param($line, $end, $shape, $how)
            if ($how -eq 'point') { $line.CellsU("${end}X").GlueToPos($shape, 0.5, 1) }
            else { $line.CellsU("${end}X").GlueTo($shape.CellsU('PinX')) }
        }
        foreach ($route in @('right-angle', 'straight', 'drawn')) {
            foreach ($how in @('dynamic', 'point')) {
                if ($route -eq 'drawn' -and $how -eq 'dynamic') { continue }
                Add-Case "free-end $how" 'group' $route { param($page, $a, $b, $c, $line) & $glue $line 'Begin' $a $how; $a; $line }
                Add-Case "outside $how" 'group' $route { param($page, $a, $b, $c, $line) & $glue $line 'Begin' $a $how; & $glue $line 'End' $b $how; $a; $line }
                Add-Case "line-only-outside $how" 'group' $route { param($page, $a, $b, $c, $line) & $glue $line 'Begin' $a $how; & $glue $line 'End' $b $how; $c; $line }
                Add-Case "nested $how" 'group' $route { param($page, $a, $b, $c, $line) & $glue $line 'Begin' $a $how; & $glue $line 'End' $b $how; $null = New-Group $page @($b, $c); $a; $line }
                Add-Case "nested-together $how" 'group' $route { param($page, $a, $b, $c, $line) & $glue $line 'Begin' $a $how; & $glue $line 'End' $b $how; $group = New-Group $page @($b, $c); $a; $line; $group }
                Add-Case "group-glued $how" 'ungroup' $route { param($page, $a, $b, $c, $line) $group = New-Group $page @($b, $c); & $glue $line 'Begin' $a $how; & $glue $line 'End' $group $how; $group }
                Add-Case "turned-group-glued $how" 'ungroup' $route { param($page, $a, $b, $c, $line) $group = New-Group $page @($b, $c); $group.CellsU('Angle').FormulaU = '0.4 rad'; & $glue $line 'Begin' $a $how; & $glue $line 'End' $group $how; $group }
                Add-Case "nested-group-glued $how" 'group' $route { param($page, $a, $b, $c, $line) $group = New-Group $page @($b, $c); & $glue $line 'Begin' $a $how; & $glue $line 'End' $group $how; $a; $line }
            }
        }
        $source = Join-Path $directory 'group-glue-native.vsdx'
        $doc.Creator = 'Test User'; $doc.SaveAs($source) | Out-Null
        foreach ($case in $cases) {
            $page = $doc.Pages.ItemFromID($case.pageId)
            $case.before = Read-Line $page $case.line
            if ($case.operation -eq 'group') { $null = New-Group $page @($case.targets | ForEach-Object { $page.Shapes.ItemFromID($_) }) }
            else { $page.Shapes.ItemFromID($case.targets[0]).Ungroup() }
            $case.after = Read-Line $page $case.line
            # The glue still works: the new group (or the first shape) moves, then what the end is glued to.
            $top = { param($id) $shape = $page.Shapes.ItemFromID($id); while ($shape.ContainingShape.Type -eq 2) { $shape = $shape.ContainingShape }; $shape }
            $mover = & $top $case.shapes[0]
            if ($case.name -like 'line-only*') { $mover = & $top $case.line }
            $mover.SetCenter($mover.CellsU('PinX').ResultIU + 1, $mover.CellsU('PinY').ResultIU + 0.5)
            $case.moved = [ordered]@{ shape = $mover.ID; x = $mover.CellsU('PinX').ResultIU; y = $mover.CellsU('PinY').ResultIU; line = Read-Line $page $case.line }
            $other = & $top $case.shapes[1]
            if ($other.ID -ne $mover.ID) {
                $other.SetCenter($other.CellsU('PinX').ResultIU + 0.5, $other.CellsU('PinY').ResultIU - 1)
                $case.followed = [ordered]@{ shape = $other.ID; x = $other.CellsU('PinX').ResultIU; y = $other.CellsU('PinY').ResultIU; line = Read-Line $page $case.line }
            }
        }
    } finally { $doc.Saved = $true; $doc.Close() }
    # The shape at the end of the connector is deleted, before the command and after it.
    foreach ($step in @('deleted', 'deletedInGroup')) {
        $doc = $app.Documents.OpenEx($source, 8)
        try {
            foreach ($case in $cases) {
                $page = $doc.Pages.ItemFromID($case.pageId)
                if ($step -eq 'deletedInGroup') {
                    if ($case.operation -ne 'group') { continue }
                    $null = New-Group $page @($case.targets | ForEach-Object { $page.Shapes.ItemFromID($_) })
                }
                $page.Shapes.ItemFromID($case.shapes[1]).Delete()
                $case.$step = Read-Line $page $case.line
            }
        } finally { $doc.Saved = $true; $doc.Close() }
    }
    [ordered]@{ application = 'Microsoft Visio'; version = $app.Version; build = $app.Build; cases = $cases } |
        ConvertTo-Json -Depth 8 -Compress | Set-Content -LiteralPath (Join-Path $directory 'group-glue-native.json') -Encoding utf8
} finally { $app.Quit() }
