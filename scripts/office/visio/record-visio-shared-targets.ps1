param([Parameter(Mandatory=$true)][string]$OutputDirectory)
# What Visio leaves when one change gives values to two cells that pass them on to one cell with SETATREF,
# and when a shape of which there are copies is formatted. `shared-targets-native.vsdx` is the drawing before,
# `shared-targets-native.json` the cells before and after. Pass a fresh directory.
$ErrorActionPreference = 'Stop'
$directory = (New-Item -ItemType Directory -Path $OutputDirectory).FullName
$app = New-Object -ComObject Visio.InvisibleApp
$app.AlertResponse = 7
$cases = [System.Collections.Generic.List[object]]::new()
function Read-Cells($sheet, $names) {
    $cells = [ordered]@{}
    foreach ($name in $names) { $cells[$name] = [ordered]@{ formula = $sheet.CellsU($name).FormulaU; value = $sheet.CellsU($name).ResultStrU('') } }
    $cells
}
# In the order given, without visSetBlastGuards.
function Set-Formulas($sheet, $values) {
    [int16[]]$stream = foreach ($name in $values.Keys) { $cell = $sheet.CellsU($name); $cell.Section; $cell.Row; $cell.Column }
    [object[]]$texts = @($values.Values)
    $null = $sheet.SetFormulas($stream, $texts, 0)
}
function Add-Target($sheet, $formula) { $null = $sheet.AddNamedRow(242, 'T', 0); $sheet.CellsU('User.T').FormulaU = $formula }
try {
    $doc = $app.Documents.Add('')
    try {
        $page = $doc.Pages.Item(1)
        $colors = $page.DrawRectangle(1, 1, 3, 2)
        Add-Target $colors 'RGB(4,5,6)'
        $colors.CellsU('FillForegnd').FormulaU = 'SETATREF(User.T)'; $colors.CellsU('LineColor').FormulaU = 'SETATREF(User.T)'
        $copy = $page.DrawRectangle(4, 1, 6, 2)
        Add-Target $copy '1 pt'
        $copy.CellsU('LineWeight').FormulaU = 'SETATREF(User.T)'
        $twin = $copy.Duplicate()
        $second = $doc.Pages.Add()
        $page.Shapes.ItemFromID($copy.ID).Copy(); $second.Paste()
        $third = $doc.Pages.Add()
        Add-Target $third.PageSheet '8 in'
        $third.PageSheet.CellsU('PageWidth').FormulaU = 'SETATREF(User.T)'; $third.PageSheet.CellsU('PageHeight').FormulaU = 'SETATREF(User.T)'
        $doc.Creator = 'Test User'
        $doc.SaveAs((Join-Path $directory 'shared-targets-native.vsdx')) | Out-Null
        function Add-Change($name, $pageId, $shapeId, $sheet, $values, $others) {
            $names = @($values.Keys) + 'User.T'
            $case = [ordered]@{ name = $name; pageId = $pageId; shapeId = $shapeId; asked = $values; before = Read-Cells $sheet $names }
            Set-Formulas $sheet $values
            $case.after = Read-Cells $sheet $names
            $case.others = @(foreach ($other in $others) { Read-Cells $other @('LineWeight', 'User.T') })
            $script:cases.Add($case)
        }
        Add-Change 'two colors' $page.ID $colors.ID $colors ([ordered]@{ FillForegnd = 'RGB(200,20,10)'; LineColor = 'RGB(20,10,200)' }) @()
        Add-Change 'one of the copies' $page.ID $copy.ID $copy ([ordered]@{ LineWeight = '3 pt' }) @($twin, $second.Shapes.Item(1))
        Add-Change 'page size' $third.ID 0 $third.PageSheet ([ordered]@{ PageWidth = '12 in'; PageHeight = '7 in' }) @()
    } finally { $doc.Saved = $true; $doc.Close() }
    [ordered]@{ application = 'Microsoft Visio'; version = $app.Version; build = $app.Build; cases = $cases } |
        ConvertTo-Json -Depth 6 -Compress | Set-Content -LiteralPath (Join-Path $directory 'shared-targets-native.json') -Encoding utf8
} finally { $app.Quit() }
