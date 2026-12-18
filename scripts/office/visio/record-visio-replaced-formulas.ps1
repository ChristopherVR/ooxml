# What a plain move, resize or rotation does to a PinX, Width or Angle that holds a formula: an
# owned invisible Visio draws one shape per formula, a second shape reads the edited cell of each,
# and Shape.SetCenter, Shape.Resize (the east handle) or Selection.Rotate edits every one.
param([Parameter(Mandatory)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
$directory = [IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Force -Path $directory | Out-Null
$definitions = @(
    @('move', 'own-cell', 'Width*2'),
    @('move', 'other-sheet', 'Sheet.1!PinX+3 in'),
    @('move', 'page-sheet', 'ThePage!PageWidth*0.5'),
    @('move', 'lookup', 'IF(CONTAINERCOUNT()>0,1 in,2 in)'),
    @('move', 'guard', 'GUARD(2 in)'),
    @('move', 'guard-factor', 'GUARD(Width)*2'),
    @('move', 'guard-branch', 'IF(TRUE,GUARD(2 in),3 in)'),
    @('move', 'guard-term', '1 in+GUARD(1 in)'),
    @('move', 'setatref', 'SETATREF(User.Target)'),
    @('move', 'bound-inside', 'BOUND(Width*1,0,FALSE,0 in,Width*4)'),
    @('move', 'bound-outside', 'BOUND(Width*1,0,FALSE,0 in,Width*1.5)'),
    @('move', 'bound-constant', 'BOUND(2 in,0,FALSE,0 in,3 in)'),
    @('move', 'bound-nested', 'BOUND(2 in,0,FALSE,0 in,3 in)*1'),
    @('resize', 'own-cell', 'User.Size*2'),
    @('resize', 'other-sheet', 'Sheet.1!Width*2'),
    @('resize', 'page-sheet', 'ThePage!PageWidth*0+2 in'),
    @('resize', 'lookup', 'IF(CONTAINERCOUNT()>0,1 in,2 in)'),
    @('resize', 'guard', 'GUARD(2 in)'),
    @('resize', 'guard-factor', 'GUARD(1 in)*2'),
    @('resize', 'guard-branch', 'IF(TRUE,GUARD(2 in),3 in)'),
    @('resize', 'bound-inside', 'BOUND(2 in,0,FALSE,0 in,5 in)'),
    @('resize', 'bound-outside', 'BOUND(2 in,0,FALSE,0 in,2.5 in)'),
    @('resize', 'bound-nested', 'BOUND(2 in,0,FALSE,0 in,2.5 in)*1'),
    @('rotate', 'own-cell', 'Width*0 deg/1 in+10 deg'),
    @('rotate', 'guard-branch', 'IF(TRUE,GUARD(10 deg),3 deg)'),
    @('rotate', 'bound-outside', 'BOUND(10 deg,0,FALSE,0 deg,20 deg)')
)
$edited = @{ move = 'PinX'; resize = 'Width'; rotate = 'Angle' }
$application = New-Object -ComObject Visio.InvisibleApp
$processId = $application.ProcessID
function Read-Cells($shape) {
    $cells = [ordered]@{}
    foreach ($name in 'PinX', 'PinY', 'Width', 'Height', 'LocPinX', 'LocPinY', 'Angle', 'User.Target', 'User.Size', 'User.Follow', 'User.Next') {
        if ($shape.CellExistsU($name, 0)) {
            $cells[$name] = [ordered]@{ formula = $shape.CellsU($name).FormulaU; value = $shape.CellsU($name).ResultIU }
        }
    }
    $cells
}
try {
    $application.AlertResponse = 7
    $document = $application.Documents.Add('')
    $page = $document.Pages.Item(1)
    [void]$page.DrawRectangle(0, 0, 1, 1)
    $cases = @()
    $row = 1
    foreach ($definition in $definitions) {
        $operation, $name, $formula = $definition
        $shape = $page.DrawRectangle(1, $row, 3, $row + 0.5)
        if ($formula -match 'User\.(Target|Size)') {
            [void]$shape.AddNamedRow(242, $Matches[1], 0)
            $shape.CellsU("User.$($Matches[1])").FormulaU = $(if ($Matches[1] -eq 'Size') { '1 in' } else { '2 in' })
        }
        $shape.CellsU($edited[$operation]).FormulaU = $formula
        $reader = $page.DrawRectangle(5, $row, 6, $row + 0.5)
        [void]$reader.AddNamedRow(242, 'Follow', 0)
        [void]$reader.AddNamedRow(242, 'Next', 0)
        $reader.CellsU('User.Follow').FormulaU = "Sheet.$($shape.ID)!$($edited[$operation])*2"
        $reader.CellsU('User.Next').FormulaU = "User.Follow+1 $(if ($operation -eq 'rotate') { 'deg' } else { 'in' })"
        $cases += [ordered]@{ operation = $operation; name = $name; formula = $formula; cell = $edited[$operation]; shapeId = [string]$shape.ID; readerId = [string]$reader.ID; before = (Read-Cells $shape) }
        $row++
    }
    [void]$document.SaveAs((Join-Path $directory 'replaced-formulas-native.vsdx'))
    foreach ($case in $cases) {
        $shape = $page.Shapes.ItemFromID([int]$case.shapeId)
        if ($case.operation -eq 'move') {
            $case.x = 4.25
            $case.y = $shape.CellsU('PinY').ResultIU + 0.5
            $shape.SetCenter($case.x, $case.y)
        } elseif ($case.operation -eq 'resize') {
            $case.grow = 1
            $shape.Resize(0, $case.grow, 65)
        } else {
            $case.turn = 45
            $selection = $page.CreateSelection(0)
            $selection.Select($shape, 2)
            $selection.Rotate($case.turn, 81, $false, 0)
        }
        $case.after = Read-Cells $shape
        $case.readerAfter = Read-Cells $page.Shapes.ItemFromID([int]$case.readerId)
    }
    $result = [ordered]@{ application = "Visio $($application.Version) build $($application.Build)"; cases = $cases }
    [IO.File]::WriteAllText((Join-Path $directory 'replaced-formulas-native.json'), (($result | ConvertTo-Json -Depth 8) + "`n"), [Text.UTF8Encoding]::new($false))
    $document.Saved = $true
} finally {
    $application.Quit()
}
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($application)
$process = Get-Process -Id $processId -ErrorAction SilentlyContinue
if ($process -and -not $process.WaitForExit(30000)) { throw "Visio process $processId is still running." }
Write-Output "Recorded; Visio process $processId ended."
