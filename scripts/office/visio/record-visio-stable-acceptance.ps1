# Reopen owned plain-text, clipboard and preservation fixtures in Microsoft Visio 16.
# First run: bun scripts/office/visio/create-visio-stable-acceptance-fixtures.ts <OutputDirectory>
param([Parameter(Mandatory=$true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
$directory = (Resolve-Path -LiteralPath $OutputDirectory).Path
$cases = @(Get-Content -LiteralPath (Join-Path $directory 'cases.json') -Raw | ConvertFrom-Json)
$application = New-Object -ComObject Visio.InvisibleApp
$document = $null

function Assert-Near($actual, $expected, $label) {
    if ([Math]::Abs([double]$actual - [double]$expected) -gt 1e-6) {
        throw "Mismatch for ${label}: actual=$actual expected=$expected"
    }
}

function Normalize-Text($value) {
    return ([string]$value).Replace("`r`n", "`n").Replace("`r", "`n")
}

try {
    $application.AlertResponse = 7
    $observations = @()
    foreach ($case in $cases) {
        Write-Host "Checking $($case.name) ($($case.file))..."
        $srcPath = Join-Path $directory $case.file
        $document = $application.Documents.OpenEx($srcPath, 202)
        $page = $document.Pages.Item([int]$case.pageIndex)
        if ($page.Shapes.Count -ne [int]$case.expectedShapeCount) {
            throw "$($case.name): expected $($case.expectedShapeCount) shapes, got $($page.Shapes.Count)"
        }
        $observedShapes = @()
        foreach ($expected in $case.shapes) {
            $shape = $page.Shapes.ItemFromID([int]$expected.id)
            $actualText = Normalize-Text $shape.Text
            $expectedText = Normalize-Text $expected.text
            if ($actualText -cne $expectedText) {
                throw "$($case.name) shape $($expected.id) text mismatch: actual='$actualText' expected='$expectedText'"
            }
            $entry = [ordered]@{ id=[int]$expected.id; text=$actualText }
            foreach ($cell in @('PinX','PinY','Width','Height')) {
                if ($null -ne $expected.$cell) {
                    $actual = [double]$shape.CellsU($cell).ResultIU
                    Assert-Near $actual ([double]$expected.$cell) "$($case.name) shape $($expected.id) $cell"
                    $entry[$cell] = $actual
                }
            }
            $observedShapes += $entry
        }
        $savedPath = Join-Path $directory ($case.name + '-native.vsdx')
        [void]$document.SaveAs($savedPath)
        $document.Saved = $true
        $document.Close()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($document)
        $document = $null

        # Reopen the Visio-saved copy and confirm every checked value survived round-trip.
        $document = $application.Documents.OpenEx($savedPath, 202)
        $page = $document.Pages.Item([int]$case.pageIndex)
        foreach ($expected in $case.shapes) {
            $shape = $page.Shapes.ItemFromID([int]$expected.id)
            $actualText = Normalize-Text $shape.Text
            $expectedText = Normalize-Text $expected.text
            if ($actualText -cne $expectedText) {
                throw "$($case.name) reopen shape $($expected.id) text mismatch: actual='$actualText' expected='$expectedText'"
            }
            foreach ($cell in @('PinX','PinY','Width','Height')) {
                if ($null -ne $expected.$cell) {
                    $actual = [double]$shape.CellsU($cell).ResultIU
                    Assert-Near $actual ([double]$expected.$cell) "$($case.name) reopen shape $($expected.id) $cell"
                }
            }
        }
        $document.Saved = $true
        $document.Close()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($document)
        $document = $null

        $observations += [ordered]@{ name=$case.name; shapeCount=$case.expectedShapeCount; shapes=$observedShapes }
    }
    [ordered]@{
        application = 'Microsoft Visio'
        version = $application.Version
        build = $application.Build
        cases = $observations
    } | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $directory 'evidence.json') -Encoding utf8
    Write-Output "All $($cases.Count) documents opened, verified, saved and reopened without repair."
} finally {
    if ($document) {
        $document.Saved = $true
        $document.Close()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($document)
    }
    $application.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($application)
}
