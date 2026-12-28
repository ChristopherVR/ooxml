# Records where Visio puts each line of text. Creates and closes only its own invisible Visio document.
# -Cases is a JSON array of
#   { id, text, width, height, cells: { name: formula }, chars: [ { begin, end, size, cells: { column: formula } } ],
#     paragraphs: [ { begin, end, cells: { column: formula } } ] }
# with one page per case: the shape's lower left corner is at 1in,1in. The run writes native.vsdx, a PDF
# whose text positions are exact, and (-Png) one PNG per page. Nothing it writes is committed as is.
param(
    [Parameter(Mandatory=$true)][string]$Cases,
    [Parameter(Mandatory=$true)][string]$OutputDirectory,
    [switch]$Png
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'visio-native-pixels.ps1')
[void](New-Item -ItemType Directory -Path $OutputDirectory -Force)
$directory = (Resolve-Path -LiteralPath $OutputDirectory).Path
$list = Get-Content -LiteralPath $Cases -Raw -Encoding utf8 | ConvertFrom-Json
# Columns of the Character section; those of the decorations are read from the shape below.
$characterColumns = @{ Font=0; Color=1; Style=2; Case=3; Pos=4; FontScale=5; Size=7; Letterspace=16; ColorTrans=17; AsianFont=51 }
$paragraphColumns = @{ IndFirst=0; IndLeft=1; IndRight=2; SpLine=3; SpBefore=4; SpAfter=5; HorzAlign=6; Flags=11 }
$application = New-Object -ComObject Visio.InvisibleApp
$document = $null
try {
    $application.AlertResponse = 7
    $document = $application.Documents.Add('')
    $extents = @()
    $first = $true
    foreach ($case in $list) {
        $page = if ($first) { $document.Pages.Item(1) } else { $document.Pages.Add() }
        $first = $false
        $page.PageSheet.CellsU('PageWidth').FormulaU = "$($case.width + 2) in"
        $page.PageSheet.CellsU('PageHeight').FormulaU = "$($case.height + 2) in"
        $shape = $page.DrawRectangle(1, 1, 1 + $case.width, 1 + $case.height)
        $shape.CellsU('LinePattern').FormulaU = '0'
        $shape.CellsU('FillPattern').FormulaU = '0'
        $shape.Text = $case.text
        foreach ($name in 'Overline', 'DblUnderline', 'Strikethru', 'DoubleStrikethrough') {
            $characterColumns[$name] = $shape.CellsU("Char.$name").Column
        }
        foreach ($cell in $case.cells.PSObject.Properties) { $shape.CellsU($cell.Name).FormulaForceU = $cell.Value }
        # A range gets its own row from its size (or alignment); its other cells are then set on that row.
        foreach ($range in @($case.chars | Where-Object { $_ })) {
            $characters = $shape.Characters
            $characters.Begin = $range.begin
            $characters.End = $range.end
            $characters.CharProps(7) = [int16]$range.size
            $row = $characters.CharPropsRow(1)
            foreach ($cell in $range.cells.PSObject.Properties) {
                $shape.CellsSRC(3, $row, $characterColumns[$cell.Name]).FormulaForceU = $cell.Value
            }
        }
        foreach ($range in @($case.paragraphs | Where-Object { $_ })) {
            $characters = $shape.Characters
            $characters.Begin = $range.begin
            $characters.End = $range.end
            $characters.ParaProps(6) = [int16]$range.align
            $row = $characters.ParaPropsRow(1)
            foreach ($cell in $range.cells.PSObject.Properties) {
                $shape.CellsSRC(4, $row, $paragraphColumns[$cell.Name]).FormulaForceU = $cell.Value
            }
        }
        $extent = [ordered]@{ id=$case.id }
        [void]$shape.AddSection(242)
        [void]$shape.AddNamedRow(242, 'W', 0)
        [void]$shape.AddNamedRow(242, 'H', 0)
        $shape.CellsU('User.W').FormulaU = 'TEXTWIDTH(TheText)'
        $shape.CellsU('User.H').FormulaU = 'TEXTHEIGHT(TheText,TxtWidth)'
        $extent.textWidth = $shape.CellsU('User.W').Result('pt')
        $extent.textHeight = $shape.CellsU('User.H').Result('pt')
        $extents += $extent
        if ($Png) {
            Export-VisioPagePng $application $page (Join-Path $directory "$($case.id).png") 192
        }
    }
    [void]$document.SaveAs((Join-Path $directory 'native.vsdx'))
    [void]$document.ExportAsFixedFormat(1, (Join-Path $directory 'native.pdf'), 1, 0)
    ConvertTo-Json -InputObject $extents -Depth 4 | Set-Content -LiteralPath (Join-Path $directory 'extents.json') -Encoding utf8
    Write-Output $directory
} finally {
    if ($null -ne $document) {
        $document.Saved = $true
        $document.Close()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($document)
    }
    $application.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($application)
}
