# What a plain move does to a PinX that holds a formula: an owned invisible Visio draws one shape
# per formula, a second shape reads each of them, and Shape.SetCenter moves every one.
param([Parameter(Mandatory)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
$directory = [IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Force -Path $directory | Out-Null
$formulas = [ordered]@{
    'own-cell'       = 'Width*2'
    'other-sheet'    = 'Sheet.1!PinX+3 in'
    'page-sheet'     = 'ThePage!PageWidth*0.5'
    'inner-guard'    = 'GUARD(Width)*2'
    'lookup'         = 'IF(CONTAINERCOUNT()>0,1 in,2 in)'
    'guard'          = 'GUARD(2 in)'
    'setatref'       = 'SETATREF(User.Target)'
}
$application = New-Object -ComObject Visio.InvisibleApp
$processId = $application.ProcessID
function Read-Cells($shape) {
    $cells = [ordered]@{}
    foreach ($name in 'PinX','PinY','Width','Height','LocPinX','LocPinY','User.Target','User.Follow','User.Next') {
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
    foreach ($name in $formulas.Keys) {
        $shape = $page.DrawRectangle(1, $row, 3, $row + 0.5)
        if ($name -eq 'setatref') {
            [void]$shape.AddNamedRow(242, 'Target', 0)
            $shape.CellsU('User.Target').FormulaU = '2 in'
        }
        $shape.CellsU('PinX').FormulaU = $formulas[$name]
        $reader = $page.DrawRectangle(5, $row, 6, $row + 0.5)
        [void]$reader.AddNamedRow(242, 'Follow', 0)
        [void]$reader.AddNamedRow(242, 'Next', 0)
        $reader.CellsU('User.Follow').FormulaU = "Sheet.$($shape.ID)!PinX*2"
        $reader.CellsU('User.Next').FormulaU = 'User.Follow+1 in'
        $cases += [ordered]@{ name = $name; formula = $formulas[$name]; shapeId = [string]$shape.ID; readerId = [string]$reader.ID; x = 4.25; y = $row + 0.75 }
        $row++
    }
    [void]$document.SaveAs((Join-Path $directory 'replaced-formulas-native.vsdx'))
    foreach ($case in $cases) {
        $shape = $page.Shapes.ItemFromID([int]$case.shapeId)
        $shape.SetCenter($case.x, $case.y)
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
