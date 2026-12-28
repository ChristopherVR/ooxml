# What Visio leaves in a layer's Color and ColorTrans when a colour is given to it, over each kind of
# formula the cell can hold, and in the shapes that read the cell. Only the cells and the saved file
# are read; Layer Properties writes the same two cells.
param([Parameter(Mandatory)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
$directory = [IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Force -Path $directory | Out-Null
$definitions = @(
    @('none', '255'), @('index', '4'), @('value', 'RGB(0,0,255)'), @('theme', 'THEMEVAL("AccentColor2")'),
    @('formula', 'RGB(User.Red,0,0)'), @('guard', 'GUARD(RGB(0,0,255))'), @('kept', 'RGB(0,0,255)')
)
$application = New-Object -ComObject Visio.InvisibleApp
$processId = $application.ProcessID
function Read-Layer($layer) {
    [ordered]@{ color = $layer.CellsC(2).FormulaU; transparency = $layer.CellsC(11).FormulaU }
}
try {
    $application.AlertResponse = 7
    $document = $application.Documents.Add('')
    $document.Creator = ''
    $page = $document.Pages.Item(1)
    [void]$page.PageSheet.AddNamedRow(242, 'Red', 0)
    $page.PageSheet.CellsU('User.Red').FormulaU = '200'
    $cases = @()
    foreach ($definition in $definitions) {
        $layer = $page.Layers.Add($definition[0])
        $layer.CellsC(2).FormulaU = $definition[1]
        $shape = $page.DrawRectangle(1, $layer.Row, 2, $layer.Row + 0.5)
        $layer.Add($shape, 0)
        $cases += [ordered]@{ name = $definition[0]; row = [string]$layer.Row; shapeId = [string]$shape.ID; before = (Read-Layer $layer) }
    }
    [void]$document.SaveAs((Join-Path $directory 'layer-edit-native.vsdx'))
    # The rows count from 1 in a formula.
    foreach ($case in $cases) {
        $shape = $page.Shapes.ItemFromID([int]$case.shapeId)
        [void]$shape.AddNamedRow(242, 'Seen', 0)
        $shape.CellsU('User.Seen').FormulaU = "ThePage!Layers.Color[$([int]$case.row + 1)]"
        $case.seenBefore = $shape.CellsU('User.Seen').ResultStrU('')
    }
    foreach ($case in $cases) {
        $layer = $page.Layers.ItemU($case.name)
        if ($case.name -ne 'kept') {
            try { $layer.CellsC(2).FormulaU = 'RGB(192,0,0)'; $layer.CellsC(11).FormulaU = '40%' }
            catch { $case.refused = $true }
        } else { $layer.CellsC(2).FormulaU = '255' }
        $case.after = Read-Layer $layer
        $case.seenAfter = $page.Shapes.ItemFromID([int]$case.shapeId).CellsU('User.Seen').ResultStrU('')
    }
    [void]$document.SaveAs((Join-Path $directory 'after.vsdx'))
    $document.Close()
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead((Join-Path $directory 'after.vsdx'))
    $reader = [IO.StreamReader]::new($zip.GetEntry('visio/pages/pages.xml').Open()); $xml = [xml]$reader.ReadToEnd(); $reader.Dispose(); $zip.Dispose()
    foreach ($row in $xml.GetElementsByTagName('Row')) {
        $case = $cases | Where-Object { $_.row -eq $row.IX -and $row.ParentNode.N -eq 'Layer' }
        if (-not $case) { continue }
        $case.saved = [ordered]@{}
        foreach ($cell in $row.Cell) { if ($cell.N -in 'Color', 'ColorTrans') { $case.saved[$cell.N] = [string]$cell.V } }
    }
    $result = [ordered]@{ application = "Visio $($application.Version) build $($application.Build)"; cases = $cases }
    [IO.File]::WriteAllText((Join-Path $directory 'layer-edit-native.json'), (($result | ConvertTo-Json -Depth 8) + "`n"), [Text.UTF8Encoding]::new($false))
} finally {
    $application.Quit()
}
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($application)
$process = Get-Process -Id $processId -ErrorAction SilentlyContinue
if ($process -and -not $process.WaitForExit(30000)) { throw "Visio process $processId is still running." }
Write-Output "Recorded; Visio process $processId ended."
