# What Visio leaves in every cell of a page after an edit whose followers are hard to reach: a line
# glued to a part of a group that follows another shape, a container that follows a shape and passes its
# line weight on to its member, a container that holds a member nobody can merge with its master, cells
# typed into a container, a stencil container that is resized, and a chart on another page than the
# edited shape. An owned invisible Visio works on copies; the cells come from the page parts it saves.
# Writes follower-reach-native.vsdx and follower-reach-native.json.
param([Parameter(Mandatory)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'visio-page-cells.ps1')
$directory = [IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Force -Path $directory | Out-Null
$lookup = 'IFERROR(CONTAINERSHEETREF(1)!LineWeight,1 pt)'
function Add-User($shape, [string]$name, [string]$formula) {
    [void]$shape.AddNamedRow(242, $name, 0); $shape.CellsU("User.$name").FormulaU = $formula
}
function Set-Container($shape) { Add-User $shape 'msvStructureType' '"Container"' }
function Add-Case([string]$operation, [string]$name, $page, $shape) {
    $page.Name = $name
    $script:cases += [ordered]@{ operation = $operation; name = $name; pageId = [string]$page.ID; shapeId = [string]$shape.ID; page = $page.Index }
}
$cases = @()
$application = New-Object -ComObject Visio.InvisibleApp
$processId = $application.ProcessID
try {
    $application.AlertResponse = 7
    $document = $application.Documents.Add('')
    $document.Creator = ''; $document.Company = ''
    # A group of two parts, a member that looks its line weight up, and a container.
    $pair = $document.Masters.Add(); $pair.NameU = 'pair'
    $parts = @($pair.DrawRectangle(0, 0, 2, 1)), @($pair.DrawRectangle(0, 1.5, 2, 2.5))
    [void]$parts[0][0].AddRow(7, 0, 153)
    $parts[0][0].CellsU('Connections.X1').FormulaU = 'Width*1'; $parts[0][0].CellsU('Connections.Y1').FormulaU = 'Height*0.5'
    $selection = $pair.CreateSelection(0); foreach ($part in $parts) { $selection.Select($part[0], 2) }
    [void]$selection.Group()
    $reader = $document.Masters.Add(); $reader.NameU = 'reader'
    $shape = $reader.DrawRectangle(0, 0, 1, 0.5)
    $shape.CellsU('LineWeight').FormulaU = $lookup; Add-User $shape 'Across' 'IFERROR(CONTAINERSHEETREF(1)!Width/4,0 in)'
    $frame = $document.Masters.Add(); $frame.NameU = 'frame'
    Set-Container ($frame.DrawRectangle(0, 0, 4, 3))

    $page = $document.Pages.Item(1)
    $first = $page.DrawRectangle(1, 7, 3, 8)
    $group = $page.Drop($pair, 4, 4)
    $part = $group.Shapes.Item(1)
    $part.CellsU('Width').FormulaU = "Sheet.$($first.ID)!Width*1"
    $line = $page.DrawLine(1, 1, 2, 2)
    $line.CellsU('EndX').GlueTo($part.CellsU('Connections.X1'))
    Add-Case 'resize' 'glued part' $page $first

    $page = $document.Pages.Add()
    $first = $page.DrawRectangle(1, 7, 3, 8)
    $box = $page.DrawRectangle(1, 1, 5, 4); Set-Container $box
    $box.CellsU('LineWeight').FormulaU = "Sheet.$($first.ID)!LineWeight"
    $box.ContainerProperties.AddMember($page.Drop($reader, 3, 2), 0)
    Add-Case 'weight' 'following container' $page $first

    $page = $document.Pages.Add()
    $box = $page.DrawRectangle(1, 1, 7, 6); Set-Container $box
    $group = $page.Drop($pair, 3, 3)
    $extra = $page.DrawRectangle(3, 3, 4, 4)
    $selection = $page.CreateSelection(0); $selection.Select($group, 2); $selection.Select($extra, 2); $selection.AddToGroup()
    $box.ContainerProperties.AddMember($group, 0)
    Add-Case 'weight' 'odd member' $page $box

    foreach ($entry in @('typed-weight', 'typed weight'), @('typed-width', 'typed user')) {
        $page = $document.Pages.Add()
        $box = $page.DrawRectangle(1, 1, 5, 4); Set-Container $box; $box.CellsU('LineWeight').FormulaU = '2 pt'
        Add-User $box 'Width' '4 in'
        $member = $page.Drop($reader, 3, 2)
        Add-User $member 'Twice' 'CONTAINERSHEETREF(1)!User.Width*2'
        $box.ContainerProperties.AddMember($member, 0)
        Add-Case $entry[0] $entry[1] $page $box
    }

    $page = $document.Pages.Add()
    $box = $page.Drop($frame, 4, 4)
    $box.ContainerProperties.AddMember($page.Drop($reader, 4, 4), 0)
    $box.ContainerProperties.ResizeAsNeeded = 0
    Add-Case 'resize' 'stencil container' $page $box

    $page = $document.Pages.Add()
    Add-Case 'weight' 'lookups elsewhere' $page $page.DrawRectangle(1, 7, 3, 8)

    $file = Join-Path $directory 'follower-reach-native.vsdx'
    [void]$document.SaveAs($file)
    $before = Read-Parts $file
    foreach ($case in $cases) {
        $shape = $document.Pages.ItemFromID([int]$case.pageId).Shapes.ItemFromID([int]$case.shapeId)
        switch ($case.operation) {
            'resize' { $shape.Resize(0, 1, 65) }
            'weight' { Set-Format $shape 'LineWeight' '4 pt' }
            'typed-weight' { $shape.CellsU('LineWeight').FormulaU = '4 pt' }
            'typed-width' { $shape.CellsU('User.Width').FormulaU = '5 in' }
        }
    }
    $changedFile = Join-Path $directory 'after.vsdx'
    [void]$document.SaveAs($changedFile)
    $after = Read-Parts $changedFile
    foreach ($case in $cases) { $case.changed = Compare-Cells $before[[string]$case.page] $after[[string]$case.page]; $case.Remove('page') }
    $document.Saved = $true; $document.Close()
    $result = [ordered]@{ application = "Visio $($application.Version) build $($application.Build)"; cases = $cases }
    [IO.File]::WriteAllText((Join-Path $directory 'follower-reach-native.json'), (($result | ConvertTo-Json -Depth 8) + "`n"), [Text.UTF8Encoding]::new($false))
} finally {
    foreach ($open in @($application.Documents)) { $open.Saved = $true }
    $application.Quit()
}
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($application)
$process = Get-Process -Id $processId -ErrorAction SilentlyContinue
if ($process -and -not $process.WaitForExit(30000)) { throw "Visio process $processId is still running." }
Write-Output "Recorded; Visio process $processId ended."
