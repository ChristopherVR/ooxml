# What formatting and page-size changes do to a cell that holds a formula: an owned invisible Visio
# draws one shape (or page) per formula and changes it with Characters.CharProps and ParaProps,
# Shape.SetFormulas without its override flag, the Bold command, or Page.ResizeToFitContents.
param([Parameter(Mandatory)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
$directory = [IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Force -Path $directory | Out-Null
# Formulas of one kind, spelt for a length, a colour or a plain number.
$formulas = [ordered]@{
    'own-cell'     = @{ length = 'Width*0.01'; color = 'LineColor'; number = 'User.Size+1' }
    'other-sheet'  = @{ length = 'Sheet.1!LineWeight*2'; color = 'Sheet.1!FillForegnd'; number = 'Sheet.1!LinePattern+1' }
    'page-sheet'   = @{ length = 'ThePage!PageWidth*0.002'; color = 'SHADE(FillBkgnd,20)'; number = 'ThePage!PageScale/1 in' }
    'lookup'       = @{ length = 'IF(CONTAINERCOUNT()>0,1 pt,2 pt)'; color = 'IF(CONTAINERCOUNT()>0,RGB(255,0,0),RGB(0,255,0))'; number = 'IF(CONTAINERCOUNT()>0,1,2)' }
    'guard'        = @{ length = 'GUARD(2 pt)'; color = 'GUARD(RGB(1,2,3))'; number = 'GUARD(2)' }
    'guard-cell'   = @{ length = 'GUARD(Width*0.01)'; color = 'GUARD(LineColor)'; number = 'GUARD(User.Size+1)' }
    'guard-branch' = @{ length = 'IF(TRUE,GUARD(2 pt),3 pt)'; color = 'IF(TRUE,GUARD(RGB(1,2,3)),RGB(9,9,9))'; number = 'IF(TRUE,GUARD(2),3)' }
    'themeguard'   = @{ length = 'THEMEGUARD(Width*0.01)'; color = 'THEMEGUARD(LineColor)'; number = 'THEMEGUARD(User.Size+1)' }
    'theme-guard'  = @{ length = 'THEMEGUARD(GUARD(2 pt))'; color = 'THEMEVAL("TextColor",GUARD(RGB(1,2,3)))'; number = 'THEMEGUARD(GUARD(2))' }
    'setatref'     = @{ length = 'SETATREF(User.Target)'; color = 'SETATREF(User.Tint)'; number = 'SETATREF(User.Size)' }
    'bound'        = @{ length = 'BOUND(2 pt,0,FALSE,0 pt,30 pt)'; number = 'BOUND(2,0,FALSE,0,30)' }
}
# operation, cell, kind of value, the value as written.
$changes = @(
    @('formulas', 'LineWeight', 'length', '3 pt'),
    @('formulas', 'FillForegnd', 'color', 'RGB(255,128,0)'),
    @('formulas', 'LinePattern', 'number', '4'),
    @('characters', 'Char.Size', 'length', '18'),
    @('characters', 'Char.Color', 'color', '2'),
    @('characters', 'Char.Style', 'number', '1'),
    @('paragraphs', 'Para.HorzAlign', 'number', '0'),
    @('bold', 'Char.Style', 'number', '1')
)
$application = New-Object -ComObject Visio.InvisibleApp
$processId = $application.ProcessID
function Read-Cells($sheet, $names) {
    $cells = [ordered]@{}
    foreach ($name in $names) {
        if ($sheet.CellExistsU($name, 0)) {
            $cells[$name] = [ordered]@{ formula = $sheet.CellsU($name).FormulaU; value = $sheet.CellsU($name).ResultIU }
        }
    }
    $cells
}
# Writes without visSetBlastGuards (2), so a guarded cell keeps its formula.
function Set-Formulas($sheet, $values) {
    [int16[]]$stream = foreach ($name in $values.Keys) { $cell = $sheet.CellsU($name); $cell.Section; $cell.Row; $cell.Column }
    [object[]]$texts = @($values.Values)
    try { [int]$sheet.SetFormulas($stream, $texts, 0) } catch { "error: $($_.Exception.HResult)" }
}
try {
    $application.AlertResponse = 7
    $document = $application.Documents.Add('')
    $page = $document.Pages.Item(1)
    $first = $page.DrawRectangle(0, 0, 1, 1)
    $first.CellsU('LineWeight').FormulaU = '1 pt'
    $first.CellsU('FillForegnd').FormulaU = 'RGB(10,20,30)'
    $cases = @()
    $row = 1
    foreach ($change in $changes) {
        $operation, $cell, $kind, $text = $change
        foreach ($name in $formulas.Keys) {
            $formula = $formulas[$name][$kind]
            if (-not $formula) { continue }
            $shape = $page.DrawRectangle(1, $row, 3, $row + 0.5)
            $shape.Text = 'Text'
            foreach ($user in @('Size', '1'), @('Target', '2 pt'), @('Tint', 'RGB(4,5,6)')) {
                [void]$shape.AddNamedRow(242, $user[0], 0)
                $shape.CellsU("User.$($user[0])").FormulaU = $user[1]
            }
            $shape.CellsU('LineColor').FormulaU = 'RGB(40,50,60)'
            $shape.CellsU($cell).FormulaU = $formula
            $cases += [ordered]@{ operation = $operation; name = $name; cell = $cell; formula = $formula; asked = $text; shapeId = [string]$shape.ID; before = (Read-Cells $shape @($cell, 'User.Size', 'User.Target', 'User.Tint')) }
            $row++
        }
    }
    # One page per formula: the width of a page that Fit to Drawing resizes, and one that a dialog-like write does.
    $pageFormulas = [ordered]@{
        'own-cell' = 'PageHeight*1.5'; 'shape' = 'Pages[Page-1]!Sheet.1!Width*9'; 'lookup' = 'IF(CONTAINERCOUNT()>0,9 in,10 in)'
        'guard' = 'GUARD(9 in)'; 'guard-cell' = 'GUARD(PageHeight*1.5)'; 'guard-branch' = 'IF(TRUE,GUARD(9 in),3 in)'
        'bound' = 'BOUND(9 in,0,FALSE,0 in,20 in)'; 'setatref' = 'SETATREF(User.Target)'
    }
    foreach ($operation in 'fit', 'page-formulas') {
        foreach ($name in $pageFormulas.Keys) {
            $target = $document.Pages.Add()
            $target.Name = "$operation $name"
            [void]$target.PageSheet.AddNamedRow(242, 'Target', 0)
            $target.PageSheet.CellsU('User.Target').FormulaU = '9 in'
            $shape = $target.DrawRectangle(1, 1, 4, 3)
            [void]$shape.AddNamedRow(242, 'Follow', 0)
            $shape.CellsU('User.Follow').FormulaU = 'ThePage!PageWidth*2'
            $target.PageSheet.CellsU('PageWidth').FormulaU = $pageFormulas[$name]
            $cases += [ordered]@{ operation = $operation; name = $name; cell = 'PageWidth'; formula = $target.PageSheet.CellsU('PageWidth').FormulaU; pageId = [string]$target.ID; readerId = [string]$shape.ID; before = (Read-Cells $target.PageSheet @('PageWidth', 'PageHeight', 'DrawingSizeType', 'DrawingResizeType', 'User.Target')) }
        }
    }
    [void]$document.SaveAs((Join-Path $directory 'replaced-format-formulas-native.vsdx'))
    $window = $application.ActiveWindow
    foreach ($case in $cases) {
        if ($case.pageId) {
            $target = $document.Pages.ItemFromID([int]$case.pageId)
            if ($case.operation -eq 'fit') { $target.ResizeToFitContents() }
            else { $case.returned = Set-Formulas $target.PageSheet ([ordered]@{ PageWidth = '12 in'; PageHeight = '7 in' }) }
            $case.after = Read-Cells $target.PageSheet @('PageWidth', 'PageHeight', 'DrawingSizeType', 'DrawingResizeType', 'User.Target')
            $case.readerAfter = Read-Cells $target.Shapes.ItemFromID([int]$case.readerId) @('User.Follow')
            continue
        }
        $shape = $page.Shapes.ItemFromID([int]$case.shapeId)
        $case.returned = try {
            switch ($case.operation) {
                'formulas' { Set-Formulas $shape ([ordered]@{ $case.cell = $case.asked }) }
                'characters' {
                    $property = @{ 'Char.Color' = 1; 'Char.Style' = 2; 'Char.Size' = 7 }[$case.cell]
                    $characters = $shape.Characters
                    [void][__ComObject].InvokeMember('CharProps', 'SetProperty', $null, $characters, @([int16]$property, [int16]$case.asked))
                    'set'
                }
                'paragraphs' {
                    [void][__ComObject].InvokeMember('ParaProps', 'SetProperty', $null, $shape.Characters, @([int16]6, [int16]$case.asked))
                    'set'
                }
                'bold' {
                    $window.Page = $page
                    $window.DeselectAll()
                    $window.Select($shape, 2)
                    $application.CommandBars.ExecuteMso('Bold')
                    'set'
                }
            }
        } catch { "error: $($_.Exception.Message)" }
        $case.after = Read-Cells $shape @($case.cell, 'User.Size', 'User.Target', 'User.Tint')
    }
    $result = [ordered]@{ application = "Visio $($application.Version) build $($application.Build)"; cases = $cases }
    [IO.File]::WriteAllText((Join-Path $directory 'replaced-format-formulas-native.json'), (($result | ConvertTo-Json -Depth 8) + "`n"), [Text.UTF8Encoding]::new($false))
    $document.Saved = $true
} finally {
    $application.Quit()
}
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($application)
$process = Get-Process -Id $processId -ErrorAction SilentlyContinue
if ($process -and -not $process.WaitForExit(30000)) { throw "Visio process $processId is still running." }
Write-Output "Recorded; Visio process $processId ended."
