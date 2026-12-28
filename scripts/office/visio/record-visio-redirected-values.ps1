# Where Visio writes the new value of a cell whose formula takes it (BOUND, SETATREF), beyond the
# plain cases of record-visio-replaced-formulas.ps1: another shape, a guarded, limited or redirected
# cell, a call used twice, limits around a redirect, lines, groups and stencil shapes, the local
# pin, flips, and an axis that a move leaves in place
# (SetCenter writes both, Selection.Move is given a distance). An owned invisible
# Visio draws one page per case: Sheet.1 is an ordinary shape, Sheet.2 the shape that is edited and
# Sheet.3 a shape that reads it.
param([Parameter(Mandatory)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
$directory = [IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Force -Path $directory | Out-Null
# operation, name, kind of shape, cells set before the edit. The pin is at 2, 2 inches, the size 2 by 1.
$redirect = 'SETATREF(User.Target)'
$bound = 'BOUND(2 in,0,FALSE,0 in,3 in)'
$definitions = @(
    @('move', 'other-shape', 'shape', [ordered]@{ PinX = 'SETATREF(Sheet.1!User.Target)' }),
    @('move', 'other-pin', 'shape', [ordered]@{ PinX = 'SETATREF(Sheet.1!PinX)' }),
    @('move', 'page-cell', 'shape', [ordered]@{ PinX = 'SETATREF(ThePage!User.Target)' }),
    @('move', 'formula-target', 'shape', [ordered]@{ 'User.Target' = 'Width*1'; PinX = $redirect }),
    @('move', 'guarded-target', 'shape', [ordered]@{ 'User.Target' = 'GUARD(2 in)'; PinX = $redirect }),
    @('move', 'limited-target', 'shape', [ordered]@{ 'User.Target' = $bound; PinX = $redirect }),
    @('move', 'chain', 'shape', [ordered]@{ 'User.Target' = 'SETATREF(User.Next)'; PinX = $redirect }),
    @('move', 'chain-limited', 'shape', [ordered]@{ 'User.Next' = $bound; 'User.Target' = 'SETATREF(User.Next)'; PinX = $redirect }),
    @('move', 'twice-one-cell', 'shape', [ordered]@{ PinX = 'SETATREF(User.Target)*0.5+SETATREF(User.Target)*0.5' }),
    @('move', 'twice-two-cells', 'shape', [ordered]@{ PinX = 'SETATREF(User.Target)+SETATREF(User.Next)*0' }),
    @('move', 'expression', 'shape', [ordered]@{ PinX = 'SETATREF(User.Target,SETATREFEXPR()-1 in)+1 in' }),
    @('move', 'expression-first', 'shape', [ordered]@{ PinX = 'SETATREF(User.Target,SETATREFEVAL(SETATREFEXPR()-1 in))+1 in' }),
    @('move', 'scaled', 'shape', [ordered]@{ PinX = 'SETATREF(User.Target)*2' }),
    @('move', 'guard-around', 'shape', [ordered]@{ PinX = 'GUARD(SETATREF(User.Target))' }),
    @('move', 'bound-around', 'shape', [ordered]@{ PinX = 'BOUND(SETATREF(User.Target),0,FALSE,0 in,3 in)' }),
    @('move', 'bound-around-inside', 'shape', [ordered]@{ PinX = 'BOUND(SETATREF(User.Target),0,FALSE,0 in,6 in)' }),
    @('move', 'bound-excluded', 'shape', [ordered]@{ PinX = 'BOUND(2 in,1,FALSE,3 in,6 in)' }),
    @('stay', 'formula', 'shape', [ordered]@{ PinX = 'Width*1' }),
    @('stay', 'guard', 'shape', [ordered]@{ PinX = 'GUARD(2 in)' }),
    @('stay', 'bound', 'shape', [ordered]@{ PinX = 'BOUND(Width*1,0,FALSE,0 in,3 in)' }),
    @('stay', 'bound-holding', 'shape', [ordered]@{ PinX = 'BOUND(9 in,0,FALSE,0 in,2 in)' }),
    @('stay', 'setatref', 'shape', [ordered]@{ 'User.Target' = 'Width*1'; PinX = $redirect }),
    @('slide', 'formula', 'shape', [ordered]@{ PinX = 'Width*1' }),
    @('slide', 'bound', 'shape', [ordered]@{ PinX = 'BOUND(Width*1,0,FALSE,0 in,3 in)' }),
    @('slide', 'setatref', 'shape', [ordered]@{ 'User.Target' = 'Width*1'; PinX = $redirect }),
    @('slide', 'formula', 'line', [ordered]@{ BeginX = 'Sheet.1!Width*0.5' }),
    @('slide', 'formula', 'group', [ordered]@{ PinX = 'Width*1' }),
    @('slide', 'formula', 'stencil', [ordered]@{ PinX = 'Width*1' }),
    @('resize', 'setatref', 'shape', [ordered]@{ Width = $redirect }),
    @('resize', 'other-shape', 'shape', [ordered]@{ Width = 'SETATREF(Sheet.1!User.Target)' }),
    @('resize', 'pin-setatref', 'shape', [ordered]@{ PinX = $redirect }),
    @('resize', 'pin-bound', 'shape', [ordered]@{ PinX = 'BOUND(2 in,0,FALSE,0 in,2.2 in)' }),
    @('resize', 'local-constant', 'shape', [ordered]@{ LocPinX = '1 in' }),
    @('resize', 'local-bound', 'shape', [ordered]@{ LocPinX = 'BOUND(1 in,0,FALSE,0 in,3 in)' }),
    @('resize', 'local-setatref', 'shape', [ordered]@{ 'User.Target' = '1 in'; LocPinX = $redirect }),
    @('rotate', 'setatref', 'shape', [ordered]@{ 'User.Target' = '10 deg'; Angle = $redirect }),
    @('flip', 'bound', 'shape', [ordered]@{ FlipX = 'BOUND(0,0,FALSE,0,1)' }),
    @('flip', 'bound-off', 'shape', [ordered]@{ FlipX = 'BOUND(0,0,FALSE,0,0)' }),
    @('flip', 'setatref', 'shape', [ordered]@{ 'User.Target' = '0'; FlipX = $redirect }),
    @('flip', 'formula', 'shape', [ordered]@{ FlipX = 'Width<1 in' }),
    @('flip', 'angle-bound', 'shape', [ordered]@{ Angle = 'BOUND(10 deg,0,FALSE,-5 deg,20 deg)' }),
    @('flip', 'angle-setatref', 'shape', [ordered]@{ 'User.Target' = '10 deg'; Angle = $redirect }),
    @('flip', 'angle-guard', 'shape', [ordered]@{ Angle = 'GUARD(10 deg)' }),
    @('flip', 'angle-formula', 'shape', [ordered]@{ Angle = 'Sheet.1!Width/1 in*5 deg' }),
    @('move', 'bound', 'line', [ordered]@{ BeginX = 'BOUND(1 in,0,FALSE,0 in,2 in)' }),
    @('move', 'setatref', 'line', [ordered]@{ 'User.Target' = '1 in'; BeginX = $redirect }),
    @('move', 'formula', 'line', [ordered]@{ BeginX = 'Sheet.1!Width*1' }),
    @('end', 'bound', 'line', [ordered]@{ BeginX = 'BOUND(1 in,0,FALSE,0 in,2 in)' }),
    @('end', 'setatref', 'line', [ordered]@{ 'User.Target' = '1 in'; BeginX = $redirect }),
    @('move', 'bound', 'group', [ordered]@{ PinX = $bound }),
    @('move', 'setatref', 'group', [ordered]@{ PinX = $redirect }),
    @('resize', 'bound', 'group', [ordered]@{ Width = 'BOUND(2 in,0,FALSE,0 in,2.5 in)' }),
    @('resize', 'setatref', 'group', [ordered]@{ Width = $redirect }),
    @('rotate', 'setatref', 'group', [ordered]@{ 'User.Target' = '10 deg'; Angle = $redirect }),
    @('move', 'bound', 'stencil', [ordered]@{ PinX = $bound }),
    @('move', 'setatref', 'stencil', [ordered]@{ PinX = $redirect }),
    @('move', 'setatref-inherited', 'stencil', [ordered]@{ }),
    @('move', 'bound-inherited', 'stencil', [ordered]@{ }),
    @('resize', 'bound', 'stencil', [ordered]@{ Width = 'BOUND(2 in,0,FALSE,0 in,2.5 in)' }),
    @('resize', 'setatref', 'stencil', [ordered]@{ Width = $redirect }),
    @('resize', 'bound-inherited', 'stencil', [ordered]@{ }),
    @('resize', 'setatref-inherited', 'stencil', [ordered]@{ }),
    @('rotate', 'setatref', 'stencil', [ordered]@{ 'User.Target' = '10 deg'; Angle = $redirect })
)
# The formula the master of an "inherited" case holds.
$masterFormulas = @{
    'move setatref-inherited' = @('PinX', $redirect); 'move bound-inherited' = @('PinX', $bound)
    'resize setatref-inherited' = @('Width', $redirect); 'resize bound-inherited' = @('Width', 'BOUND(2 in,0,FALSE,0 in,2.5 in)')
}
$application = New-Object -ComObject Visio.InvisibleApp
$processId = $application.ProcessID
$names = 'PinX', 'PinY', 'Width', 'Height', 'LocPinX', 'LocPinY', 'Angle', 'FlipX', 'BeginX', 'BeginY', 'EndX', 'EndY', 'User.Target', 'User.Next', 'User.Follow'
function Read-Cells($shape) {
    $cells = [ordered]@{}
    foreach ($name in $names) {
        if ($shape.CellExistsU($name, 0)) {
            $cells[$name] = [ordered]@{ formula = $shape.CellsU($name).FormulaU; value = $shape.CellsU($name).ResultIU }
        }
    }
    $cells
}
function Read-Page($page) {
    $sheets = [ordered]@{ page = [ordered]@{ 'User.Target' = [ordered]@{ formula = $page.PageSheet.CellsU('User.Target').FormulaU; value = $page.PageSheet.CellsU('User.Target').ResultIU } } }
    foreach ($shape in $page.Shapes) { $sheets[[string]$shape.ID] = Read-Cells $shape }
    $sheets
}
function Add-User($sheet) {
    foreach ($name in 'Target', 'Next') {
        [void]$sheet.AddNamedRow(242, $name, 0)
        $sheet.CellsU("User.$name").FormulaU = '2 in'
    }
}
try {
    $application.AlertResponse = 7
    $document = $application.Documents.Add('')
    $masters = @{}
    foreach ($key in @('plain') + $masterFormulas.Keys) {
        $master = $document.Masters.Add()
        $master.NameU = $key
        $shape = $master.DrawRectangle(1, 1.5, 3, 2.5)
        Add-User $shape
        if ($masterFormulas[$key]) { $shape.CellsU($masterFormulas[$key][0]).FormulaU = $masterFormulas[$key][1] }
        $masters[$key] = $master
    }
    $page = $document.Pages.Item(1)
    $cases = @()
    foreach ($definition in $definitions) {
        $operation, $name, $kind, $values = $definition
        if ($cases.Count) { $page = $document.Pages.Add() }
        $page.Name = "$kind $operation $name"
        [void]$page.PageSheet.AddNamedRow(242, 'Target', 0)
        $page.PageSheet.CellsU('User.Target').FormulaU = '2 in'
        $first = $page.DrawRectangle(1, 7, 3, 8)
        Add-User $first
        if ($kind -eq 'line') { $shape = $page.DrawLine(1, 2, 3, 2) }
        elseif ($kind -eq 'stencil') {
            $key = "$operation $name"
            $shape = $page.Drop($masters[$(if ($masterFormulas[$key]) { $key } else { 'plain' })], 2, 2)
        } else { $shape = $page.DrawRectangle(1, 1.5, 3, 2.5) }
        if ($kind -eq 'group') {
            $selection = $page.CreateSelection(0)
            $selection.Select($shape, 2)
            $shape = $selection.Group()
        }
        if ($kind -ne 'stencil') { Add-User $shape }
        foreach ($cell in $values.Keys) { $shape.CellsU($cell).FormulaU = $values[$cell] }
        $reader = $page.DrawRectangle(5, 7, 6, 8)
        [void]$reader.AddNamedRow(242, 'Follow', 0)
        $changed = @{ move = 'PinX'; stay = 'PinX'; slide = 'PinX'; resize = 'Width'; rotate = 'Angle'; flip = 'FlipX'; end = 'BeginX' }[$operation]
        $reader.CellsU('User.Follow').FormulaU = "Sheet.$($shape.ID)!$changed*2"
        $case = [ordered]@{ operation = $operation; kind = $kind; name = $name; cell = $changed; pageId = [string]$page.ID; shapeId = [string]$shape.ID; readerId = [string]$reader.ID; otherId = [string]$first.ID }
        $case.before = Read-Page $page
        $cases += $case
    }
    [void]$document.SaveAs((Join-Path $directory 'redirected-values-native.vsdx'))
    foreach ($case in $cases) {
        $page = $document.Pages.ItemFromID([int]$case.pageId)
        $shape = $page.Shapes.ItemFromID([int]$case.shapeId)
        $case.error = $null
        try {
            switch ($case.operation) {
                'move' { $shape.SetCenter($shape.CellsU('PinX').ResultIU + 2.25, $shape.CellsU('PinY').ResultIU + 1) }
                'stay' { $shape.SetCenter($shape.CellsU('PinX').ResultIU, $shape.CellsU('PinY').ResultIU + 1) }
                'resize' { $shape.Resize(0, 1, 65) }
                'rotate' { $selection = $page.CreateSelection(0); $selection.Select($shape, 2); $selection.Rotate(45, 81, $false, 0) }
                'flip' { $shape.FlipHorizontal() }
                'slide' { $selection = $page.CreateSelection(0); $selection.Select($shape, 2); $selection.Move(0, 1) }
                'end' { $shape.SetBegin(2.5, 3) }
            }
        } catch { $case.error = $_.Exception.InnerException ? $_.Exception.InnerException.Message : $_.Exception.Message }
        # Only what the edit changed: every other cell is as before.
        $after = Read-Page $page
        $case.changed = [ordered]@{}
        foreach ($sheet in $after.Keys) {
            foreach ($cell in $after[$sheet].Keys) {
                $old, $new = $case.before[$sheet][$cell], $after[$sheet][$cell]
                if ($old.formula -eq $new.formula -and $old.value -eq $new.value) { continue }
                if (-not $case.changed[$sheet]) { $case.changed[$sheet] = [ordered]@{} }
                $case.changed[$sheet][$cell] = $new
            }
        }
        $case.before = $case.before[$case.shapeId]
    }
    $result = [ordered]@{ application = "Visio $($application.Version) build $($application.Build)"; cases = $cases }
    [IO.File]::WriteAllText((Join-Path $directory 'redirected-values-native.json'), (($result | ConvertTo-Json -Depth 8) + "`n"), [Text.UTF8Encoding]::new($false))
    $document.Saved = $true
} finally {
    $application.Quit()
}
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($application)
$process = Get-Process -Id $processId -ErrorAction SilentlyContinue
if ($process -and -not $process.WaitForExit(30000)) { throw "Visio process $processId is still running." }
Write-Output "Recorded; Visio process $processId ended."
