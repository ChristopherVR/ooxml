# What Visio leaves in every cell of a page after an edit that other formulas follow: the line weight
# and fill of a cross-functional flowchart (read through CONTAINERSHEETREF and copied by the parts of a
# stencil shape), a guarded SETATREF reached through a chain or a set expression, and stencil shapes
# whose cells follow an ordinary shape. An owned invisible Visio works on copies; the cells come from
# the page parts it saves before and after the edit.
# Writes followed-formulas-native.vsdx, cross-functional-native-style4.vsdx,
# cross-functional-native-lookups.vsdx and followed-formulas-native.json.
param(
    [Parameter(Mandatory)][string]$OutputDirectory,
    [string]$Fixtures = (Join-Path $PSScriptRoot '../../../src/core/visio/__fixtures__')
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$directory = [IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Force -Path $directory | Out-Null
$redirect = 'SETATREF(User.Target)'
$expression = 'SETATREF(User.Target,SETATREFEVAL(SETATREFEXPR()-1 in))+1 in'
$written = 'SETATREF(User.Target,SETATREFEXPR()-1 in)+1 in'
$chain = [ordered]@{ 'User.Target' = 'SETATREF(User.Next)'; PinX = $redirect }
function New-Cells($first, $second) { $all = [ordered]@{}; foreach ($part in $first, $second) { foreach ($key in $part.Keys) { $all[$key] = $part[$key] } }; $all }
# operation, name, kind, cells of the edited shape, cells of Sheet.1. The pin is at 2, 2 and the size 2 by 1.
$definitions = @(
    @('move', 'chain-guarded', 'shape', (New-Cells @{ 'User.Next' = 'GUARD(2 in)' } $chain)),
    @('move', 'chain-guarded-cell', 'shape', (New-Cells @{ 'User.Next' = 'GUARD(Width*1)' } $chain)),
    @('move', 'guard-around-chain', 'shape', [ordered]@{ 'User.Target' = 'SETATREF(User.Next)'; PinX = "GUARD($redirect)" }),
    @('move', 'chain-guard-inside', 'shape', [ordered]@{ 'User.Target' = 'GUARD(SETATREF(User.Next))'; PinX = $redirect }),
    @('move', 'evaluated-guarded', 'shape', [ordered]@{ 'User.Target' = 'GUARD(1 in)'; PinX = $expression }),
    @('move', 'written-guarded', 'shape', [ordered]@{ 'User.Target' = 'GUARD(1 in)'; PinX = $written }),
    @('move', 'guard-around-evaluated', 'shape', [ordered]@{ 'User.Target' = '1 in'; PinX = "GUARD($expression)" }),
    @('move', 'other-sheet-guarded', 'shape', [ordered]@{ PinX = 'SETATREF(Sheet.1!User.Target)' }, @{ 'User.Target' = 'GUARD(2 in)' }),
    @('move', 'page-guarded', 'shape', [ordered]@{ PinX = 'SETATREF(ThePage!User.Target)' }),
    @('move', 'guarded-other-formula', 'shape', [ordered]@{ 'User.Target' = 'GUARD(2 in)'; PinX = $redirect; PinY = 'Height*2' }),
    @('move', 'guarded-other-bound', 'shape', [ordered]@{ 'User.Target' = 'GUARD(2 in)'; PinX = $redirect; PinY = 'BOUND(2 in,0,FALSE,0 in,2.5 in)' }),
    @('move', 'guarded-other-redirect', 'shape', [ordered]@{ 'User.Target' = 'GUARD(2 in)'; PinX = $redirect; PinY = 'SETATREF(User.Next)' }),
    @('move', 'guarded-both', 'shape', [ordered]@{ 'User.Target' = 'GUARD(2 in)'; PinX = $redirect; PinY = 'SETATREF(User.Target)' }),
    @('move', 'guarded-scaled', 'shape', [ordered]@{ 'User.Target' = 'GUARD(1 in)'; PinX = 'SETATREF(User.Target)*2' }),
    @('move', 'plain-guard', 'shape', [ordered]@{ PinX = 'GUARD(2 in)' }),
    @('move', 'guarded', 'stencil', [ordered]@{ 'User.Target' = 'GUARD(2 in)'; PinX = $redirect }),
    @('move', 'guarded-chain', 'stencil', (New-Cells @{ 'User.Next' = 'GUARD(2 in)' } $chain)),
    @('move', 'evaluated', 'stencil', [ordered]@{ 'User.Target' = '1 in'; PinX = $expression }),
    @('move', 'written', 'stencil', [ordered]@{ 'User.Target' = '1 in'; PinX = $written }),
    @('move', 'plain-guard', 'stencil', [ordered]@{ PinX = 'GUARD(2 in)' }),
    @('move', 'guarded-inherited', 'guarded', [ordered]@{}),
    @('move', 'evaluated-inherited', 'evaluated', [ordered]@{}),
    @('move', 'written-inherited', 'written', [ordered]@{}),
    @('weight', 'evaluated', 'shape', [ordered]@{ 'User.Target' = '2 pt'; LineWeight = 'SETATREF(User.Target,SETATREFEVAL(SETATREFEXPR()*2))/2' }),
    @('weight', 'written', 'shape', [ordered]@{ 'User.Target' = '2 pt'; LineWeight = 'SETATREF(User.Target,SETATREFEXPR()*2)/2' }),
    @('weight', 'chain-evaluated', 'shape', [ordered]@{ 'User.Next' = '2 pt'; 'User.Target' = 'SETATREF(User.Next,SETATREFEVAL(SETATREFEXPR()*2))/2'; LineWeight = $redirect }),
    @('weight', 'own-reader', 'shape', [ordered]@{ 'User.Target' = 'LineWeight*3'; 'User.Next' = 'User.Target+1 pt' }),
    @('fill', 'own-reader', 'shape', [ordered]@{ 'User.Target' = 'FillForegnd'; LineColor = 'User.Target' }),
    @('weight', 'other-reader', 'shape', [ordered]@{}, @{ 'User.Next' = 'Sheet.2!LineWeight*2' }),
    @('fill', 'other-reader', 'shape', [ordered]@{}, @{ FillForegnd = 'Sheet.2!FillForegnd' }),
    @('weight', 'part', 'copies', [ordered]@{}),
    @('fill', 'part', 'copies', [ordered]@{}),
    @('weight', 'whole', 'copies', [ordered]@{}),
    @('fill', 'whole', 'copies', [ordered]@{}),
    @('source-move', 'user', 'stencil', [ordered]@{ 'User.Target' = 'Sheet.1!PinX*2' }),
    @('source-move', 'pin', 'stencil', [ordered]@{ PinX = 'Sheet.1!PinX+1 in' }),
    @('source-resize', 'width', 'stencil', [ordered]@{ Width = 'Sheet.1!Width*1.5' }),
    @('source-resize', 'inherited-chain', 'stencil', [ordered]@{ 'User.Target' = 'Sheet.1!Width*1' }),
    @('source-resize', 'width', 'copies', [ordered]@{ Width = 'Sheet.1!Width*1.5' }),
    @('source-resize', 'guarded-width', 'stencil', [ordered]@{ Width = 'GUARD(Sheet.1!Width*1.5)' }),
    @('source-rotate', 'angle', 'stencil', [ordered]@{ Angle = 'Sheet.1!Angle*2' })
)
function Read-Parts([string]$path) {
    # Every cell of every page part: page part name, then `shape|section|row|cell` with V, U and F.
    $pages = [ordered]@{}
    # Visio keeps the saved file open.
    $file = [IO.File]::Open($path, 'Open', 'Read', 'ReadWrite, Delete')
    $zip = [IO.Compression.ZipArchive]::new($file, 'Read')
    try {
        foreach ($entry in $zip.Entries | Where-Object { $_.FullName -match '^visio/pages/page\d+\.xml$' }) {
            $xml = [xml]::new(); $stream = $entry.Open(); try { $xml.Load($stream) } finally { $stream.Dispose() }
            $cells = [ordered]@{}
            foreach ($node in $xml.GetElementsByTagName('Cell')) {
                $keys = @($node.GetAttribute('N')); $owner = $node.ParentNode
                while ($owner.LocalName -ne 'Shape') {
                    if ($owner.LocalName -eq 'PageSheet' -or -not $owner.ParentNode) { break }
                    $index = $owner.GetAttribute('IX'); $label = $owner.GetAttribute('N')
                    $keys = @($(if ($owner.LocalName -eq 'Section') { if ($index) { "$label`:$index" } else { $label } } elseif ($label) { $label } else { $index })) + $keys
                    $owner = $owner.ParentNode
                }
                if ($owner.LocalName -ne 'Shape') { continue }
                $value = [ordered]@{ V = $node.GetAttribute('V') }
                foreach ($name in 'U', 'F', 'E') { if ($node.HasAttribute($name)) { $value[$name] = $node.GetAttribute($name) } }
                $cells["$($owner.GetAttribute('ID'))|$($keys -join '|')"] = $value
            }
            $pages[($entry.Name -replace '\D', '')] = $cells
        }
    } finally { $zip.Dispose(); $file.Dispose() }
    $pages
}
function Compare-Cells($before, $after) {
    $changed = [ordered]@{}
    foreach ($key in $after.Keys) {
        if (($before[$key] | ConvertTo-Json -Compress) -cne ($after[$key] | ConvertTo-Json -Compress)) { $changed[$key] = $after[$key] }
    }
    foreach ($key in $before.Keys) { if (-not $after.Contains($key)) { $changed[$key] = $null } }
    $changed
}
# Without visSetBlastGuards (2) a guarded cell keeps its formula, as it does for a command.
function Set-Format($shape, [string]$name, [string]$formula) {
    $cell = $shape.CellsU($name)
    [int16[]]$stream = $cell.Section, $cell.Row, $cell.Column
    try { [void]$shape.SetFormulas($stream, [object[]]@($formula), 0) } catch { }
    if ($shape.Type -eq 2) { foreach ($part in $shape.Shapes) { Set-Format $part $name $formula } }
}
function Add-User($sheet) {
    foreach ($name in 'Target', 'Next') { [void]$sheet.AddNamedRow(242, $name, 0); $sheet.CellsU("User.$name").FormulaU = '2 in' }
}
# Until the flowchart add-in of Visio is ready, a change takes the lanes out of their list: tried again.
function Save-Chart([string]$name, [scriptblock]$change) {
    $path = Join-Path $directory "$name.vsdx"
    foreach ($attempt in 1..10) {
        Copy-Item -Force (Join-Path $Fixtures 'cross-functional-native.vsdx') $path
        $chart = $application.Documents.OpenEx($path, 200)
        $sheet = $chart.Pages.Item(1)
        & $change $sheet
        $whole = -not (6, 9 | Where-Object { $sheet.Shapes.ItemFromID($_).CellsU('Relationships').FormulaU -notmatch 'DEPENDSON\(5,' })
        if ($whole) { [void]$chart.SaveAs($path) }
        $chart.Saved = $true; $chart.Close()
        if ($whole) { return }
    }
    throw "The lanes of $name left their list."
}
$weight = '4 pt'; $color = 'RGB(200,40,60)'
$application = New-Object -ComObject Visio.InvisibleApp
$processId = $application.ProcessID
try {
    $application.AlertResponse = 7
    $document = $application.Documents.Add('')
    $document.Creator = ''; $document.Company = ''
    $plain = $document.Masters.Add(); $plain.NameU = 'plain'
    $shape = $plain.DrawRectangle(1, 1.5, 3, 2.5); Add-User $shape
    $shape.CellsU('Height').FormulaU = 'Width*0.5'
    $shape.CellsU('User.Next').FormulaU = 'User.Target*0.5+Height'
    $masters = @{ stencil = $plain }
    foreach ($entry in @('guarded', 'GUARD(2 in)', $redirect), @('evaluated', '1 in', $expression), @('written', '1 in', $written)) {
        $master = $document.Masters.Add(); $master.NameU = $entry[0]
        $shape = $master.DrawRectangle(1, 1.5, 3, 2.5); Add-User $shape
        $shape.CellsU('User.Target').FormulaU = $entry[1]; $shape.CellsU('PinX').FormulaU = $entry[2]
        $masters[$entry[0]] = $master
    }
    # A group: the second part copies the first, and the third keeps its copies guarded.
    $copies = $document.Masters.Add(); $copies.NameU = 'copies'
    $source = $copies.DrawRectangle(1, 1.5, 1.6, 2.5); $copy = $copies.DrawRectangle(1.7, 1.5, 2.3, 2.5); $kept = $copies.DrawRectangle(2.4, 1.5, 3, 2.5)
    foreach ($part in $copy, $kept) { Add-User $part }
    $selection = $copies.CreateSelection(0); foreach ($part in $source, $copy, $kept) { $selection.Select($part, 2) }
    $group = $selection.Group(); Add-User $group
    $from = "Sheet.$($source.ID)!"
    foreach ($entry in @{ FillForegnd = "${from}FillForegnd"; LineColor = "${from}LineColor"; LineWeight = "THEMEGUARD(${from}LineWeight*2)"; 'User.Target' = 'LineWeight+1 pt'; 'User.Next' = "${from}FillForegnd" }.GetEnumerator()) { $copy.CellsU($entry.Key).FormulaU = $entry.Value }
    foreach ($entry in @{ FillForegnd = "GUARD(${from}FillForegnd)"; LineWeight = "GUARD(${from}LineWeight*0.5)"; 'User.Target' = "IF(${from}LineWeight>3 pt,1,0)" }.GetEnumerator()) { $kept.CellsU($entry.Key).FormulaU = $entry.Value }
    $masters['copies'] = $copies
    $cases = @()
    $page = $document.Pages.Item(1)
    foreach ($definition in $definitions) {
        $operation, $name, $kind, $values, $firstValues = $definition
        if ($cases.Count) { $page = $document.Pages.Add() }
        $page.Name = "$kind $operation $name"
        [void]$page.PageSheet.AddNamedRow(242, 'Target', 0)
        $page.PageSheet.CellsU('User.Target').FormulaU = $(if ($name -eq 'page-guarded') { 'GUARD(2 in)' } else { '2 in' })
        $first = $page.DrawRectangle(1, 7, 3, 8); Add-User $first
        if ($kind -eq 'shape') { $shape = $page.DrawRectangle(1, 1.5, 3, 2.5); Add-User $shape }
        else { $shape = $page.Drop($masters[$kind], 2, 2) }
        foreach ($cell in $values.Keys) { $shape.CellsU($cell).FormulaU = $values[$cell] }
        if ($firstValues) { foreach ($cell in $firstValues.Keys) { $first.CellsU($cell).FormulaU = $firstValues[$cell] } }
        $target = $shape
        if ($operation -like 'source-*') { $target = $first } elseif ($name -eq 'part') { $target = $shape.Shapes.Item(1) }
        $cases += [ordered]@{ operation = $operation; kind = $kind; name = $name; pageId = [string]$page.ID; shapeId = [string]$target.ID; page = $page.Index }
    }
    $file = Join-Path $directory 'followed-formulas-native.vsdx'
    [void]$document.SaveAs($file)
    $before = Read-Parts $file
    foreach ($case in $cases) {
        $shape = $document.Pages.ItemFromID([int]$case.pageId).Shapes.ItemFromID([int]$case.shapeId)
        try {
            switch -Regex ($case.operation) {
                'move$' { $shape.SetCenter($shape.CellsU('PinX').ResultIU + 2.25, $shape.CellsU('PinY').ResultIU + 1) }
                'resize$' { $shape.Resize(0, 1, 65) }
                'rotate$' { $shape.CellsU('Angle').FormulaU = '20 deg' }
                'weight' { Set-Format $shape 'LineWeight' $weight }
                'fill' { Set-Format $shape 'FillForegnd' $color }
            }
        } catch { $case.error = $_.Exception.InnerException ? $_.Exception.InnerException.Message : $_.Exception.Message }
    }
    $changedFile = Join-Path $directory 'after.vsdx'
    [void]$document.SaveAs($changedFile)
    $after = Read-Parts $changedFile
    foreach ($case in $cases) { $case.changed = Compare-Cells $before[[string]$case.page] $after[[string]$case.page]; $case.Remove('page') }
    $document.Saved = $true; $document.Close()

    # The flowcharts: chart style 1 and 3 as they were recorded, and style 4, whose parts copy the fill.
    Save-Chart 'cross-functional-native-style4' { param($sheet) $sheet.Shapes.ItemFromID(1).CellsU('User.visCFFStyle').FormulaForceU = '4' }
    # Which sheet each form of the lookups finds: from the swimlane list (4), a lane (6), its body (7)
    # and a shape inside the lane. Every row copies the line weight of the sheet it finds.
    Save-Chart 'cross-functional-native-lookups' {
        param($sheet)
        $member = $sheet.DrawRectangle(4, 4, 5, 4.5)
        $sheet.Shapes.ItemFromID(6).ContainerProperties.AddMember($member, 0)
        $outside = $sheet.DrawRectangle(0.2, 0.2, 0.6, 0.4)
        $forms = [ordered]@{
            First = 'CONTAINERSHEETREF(1)'; Second = 'CONTAINERSHEETREF(2)'; Third = 'CONTAINERSHEETREF(3)'; List = 'LISTSHEETREF()'
            Frame = 'CONTAINERSHEETREF(1,"CFF Container")'; Lane = 'CONTAINERSHEETREF(1,"Swimlane")'; OfList = 'CONTAINERSHEETREF(LISTSHEETREF(),1)'
            OfListFrame = 'CONTAINERSHEETREF(LISTSHEETREF(),1,"CFF Container")'; OfFirst = 'CONTAINERSHEETREF(CONTAINERSHEETREF(1),1)'
        }
        foreach ($shape in @(4, 6, 7, 1 | ForEach-Object { $sheet.Shapes.ItemFromID($_) }) + $member, $outside) {
            foreach ($form in $forms.Keys) {
                [void]$shape.AddNamedRow(242, "Find$form", 0)
                $shape.CellsU("User.Find$form").FormulaU = "IFERROR($($forms[$form])!LineWeight*2,0 pt)"
            }
        }
    }
    $charts = @()
    foreach ($drawing in 'cross-functional-native', 'cross-functional-native-style3', 'cross-functional-native-style4', 'cross-functional-native-lookups', 'bent-straight-native') {
        # The last one has a connector that is glued to nothing.
        $source = if ($drawing -match 'style4|lookups') { Join-Path $directory "$drawing.vsdx" } else { Join-Path $Fixtures "$drawing.vsdx" }
        foreach ($edit in @('weight', 1), @('weight', 4), @('weight', 6), @('weight', 7), @('weight', 12), @('fill', 1), @('fill', 6), @('fill', 7)) {
            if ($drawing -like '*lookups' -and $edit[0] -eq 'fill') { continue }
            if ($drawing -eq 'bent-straight-native' -and $edit[1] -ne 1) { continue }
            $copy = Join-Path $directory 'chart.vsdx'; Copy-Item -Force $source $copy
            $chart = $application.Documents.OpenEx($copy, 200)
            # Saved once untouched, so what Visio writes anew on every save is not taken for the edit.
            [void]$chart.SaveAs($copy); $start = Read-Parts $copy
            $shape = $chart.Pages.Item(1).Shapes.ItemFromID([int]$edit[1])
            if ($edit[0] -eq 'weight') { Set-Format $shape 'LineWeight' $weight } else { Set-Format $shape 'FillForegnd' $color }
            [void]$chart.SaveAs($copy); $end = Read-Parts $copy
            $charts += [ordered]@{ drawing = $drawing; operation = $edit[0]; pageId = [string]$chart.Pages.Item(1).ID; shapeId = [string]$edit[1]; changed = Compare-Cells $start['1'] $end['1'] }
            $chart.Saved = $true; $chart.Close()
        }
    }
    $result = [ordered]@{ application = "Visio $($application.Version) build $($application.Build)"; weight = $weight; color = $color; cases = $cases; charts = $charts }
    [IO.File]::WriteAllText((Join-Path $directory 'followed-formulas-native.json'), (($result | ConvertTo-Json -Depth 8) + "`n"), [Text.UTF8Encoding]::new($false))
} finally {
    foreach ($open in @($application.Documents)) { $open.Saved = $true }
    $application.Quit()
}
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($application)
$process = Get-Process -Id $processId -ErrorAction SilentlyContinue
if ($process -and -not $process.WaitForExit(30000)) { throw "Visio process $processId is still running." }
Write-Output "Recorded; Visio process $processId ended."
