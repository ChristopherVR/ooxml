# Native reference: which paragraph of a table row's first cell links the row to what follows.
# Fresh documents in a hidden Word instance. Every line is 20 pt exactly (Normal: no spacing, no
# widow control) and the body holds 40 lines. `filler` one-line paragraphs come before a two-column
# table without borders or vertical cell padding; each row's first cell holds `lines` one-line
# paragraphs, those numbered in `keep` with keepNext, and its second cell one line (`d<row>`, kept
# when `otherKeep`). The one-line paragraph `after` follows the table.
# Records, for every paragraph from the last two filler lines on, its first line's page.
# Usage: pwsh -File record-word-row-keep-paragraph.ps1 -Output <file.json>
param(
    [string]$Output = (Join-Path $env:TEMP 'word-row-keep-paragraph.json')
)
$ErrorActionPreference = 'Stop'

function New-Row([int]$lines, [int[]]$keep, [bool]$cantSplit, [bool]$otherKeep = $false) {
    [ordered]@{ lines = $lines; keep = $keep; cantSplit = $cantSplit; otherKeep = $otherKeep }
}
function Get-Label([int[]]$keep) { if ($keep.Count) { 'k' + ($keep -join '') } else { 'none' } }

$specs = @()
foreach ($mode in 14, 15) {
    foreach ($cantSplit in $false, $true) {
        $split = if ($cantSplit) { 'cant' } else { 'split' }
        # A three-line row that ends on the last body line, followed by a paragraph or by a row
        # that cannot split.
        foreach ($keep in @(@(), @(0), @(1), @(2), @(0, 1, 2), @(0, 2), @(1, 2), @(0, 1))) {
            $row = New-Row 3 $keep $cantSplit
            $specs += [ordered]@{ name = "m$mode-end-$(Get-Label $keep)-$split-para"; mode = $mode; filler = 37; rows = @($row) }
            $specs += [ordered]@{ name = "m$mode-end-$(Get-Label $keep)-$split-row"; mode = $mode; filler = 37; rows = @($row, (New-Row 1 @() $true)) }
        }
        # Two such rows that end on the last body line: does the first move with the second?
        foreach ($pair in @(@(@(0), @(0)), @(@(2), @(2)), @(@(0, 1, 2), @(0, 1, 2)), @(@(), @(0)), @(@(0), @()))) {
            $label = (Get-Label $pair[0]) + '-' + (Get-Label $pair[1])
            $first = New-Row 3 $pair[0] $cantSplit
            $second = New-Row 3 $pair[1] $cantSplit
            $specs += [ordered]@{ name = "m$mode-chain-$label-$split-para"; mode = $mode; filler = 34; rows = @($first, $second) }
            $specs += [ordered]@{ name = "m$mode-chain-$label-$split-row"; mode = $mode; filler = 34; rows = @($first, $second, (New-Row 1 @() $true)) }
        }
    }
    # The keepNext paragraph is in the second cell only.
    $specs += [ordered]@{ name = "m$mode-end-other0-split-para"; mode = $mode; filler = 37; rows = @((New-Row 3 @() $false $true)) }
    # A five-line splittable row with room for three of its lines.
    foreach ($keep in @(@(), @(0), @(4), @(0, 1, 2, 3, 4))) {
        $row = New-Row 5 $keep $false
        $specs += [ordered]@{ name = "m$mode-long-$(Get-Label $keep)-split-para"; mode = $mode; filler = 37; rows = @($row) }
        $specs += [ordered]@{ name = "m$mode-long-$(Get-Label $keep)-split-row"; mode = $mode; filler = 37; rows = @($row, (New-Row 1 @() $true)) }
    }
}

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$cases = @()
try {
    foreach ($spec in $specs) {
        $document = $word.Documents.Add()
        try {
            $document.SetCompatibilityMode($spec.mode)
            $setup = $document.PageSetup
            $setup.PageWidth = 600
            $setup.PageHeight = 1000
            $setup.TopMargin = 100
            $setup.BottomMargin = 100
            $setup.LeftMargin = 100
            $setup.RightMargin = 100
            $normal = $document.Styles.Item(-1)
            $normal.Font.Name = 'Arial'
            $normal.Font.Size = 10
            $normal.ParagraphFormat.SpaceBefore = 0
            $normal.ParagraphFormat.SpaceAfter = 0
            $normal.ParagraphFormat.LineSpacingRule = 4
            $normal.ParagraphFormat.LineSpacing = 20
            $normal.ParagraphFormat.WidowControl = 0
            $normal.ParagraphFormat.KeepWithNext = 0
            $filler = (1..$spec.filler | ForEach-Object { "f$_" }) -join "`r"
            $document.Content.Text = "$filler`r`rafter"
            $anchor = $document.Paragraphs.Item($spec.filler + 1).Range
            $table = $document.Tables.Add($anchor, $spec.rows.Count, 2)
            $table.Borders.Enable = 0
            $table.TopPadding = 0
            $table.BottomPadding = 0
            for ($r = 0; $r -lt $spec.rows.Count; $r++) {
                $row = $spec.rows[$r]
                $table.Rows.Item($r + 1).AllowBreakAcrossPages = $(if ($row.cantSplit) { 0 } else { -1 })
                $table.Cell($r + 1, 1).Range.Text = (0..($row.lines - 1) | ForEach-Object { "r$($r + 1)c$_" }) -join "`r"
                $table.Cell($r + 1, 2).Range.Text = "d$($r + 1)"
                foreach ($index in $row.keep) { $table.Cell($r + 1, 1).Range.Paragraphs.Item($index + 1).KeepWithNext = -1 }
                if ($row.otherKeep) { $table.Cell($r + 1, 2).Range.Paragraphs.Item(1).KeepWithNext = -1 }
            }
            $document.Repaginate()
            $pages = [ordered]@{}
            foreach ($paragraph in $document.Paragraphs) {
                $text = $paragraph.Range.Text.Trim([char[]]@([char]13, [char]7, [char]12))
                if (-not $text) { continue }
                if ($text -match '^f(\d+)$' -and [int]$Matches[1] -lt $spec.filler - 1) { continue }
                $pages[$text] = [int]$document.Range($paragraph.Range.Start, $paragraph.Range.Start).Information(3)
            }
            $cases += [ordered]@{ name = $spec.name; mode = $spec.mode; filler = $spec.filler; rows = $spec.rows; pages = $pages }
            Write-Host ($spec.name + ' ' + (($pages.GetEnumerator() | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ' '))
        } finally {
            $document.Close(0)
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($document) | Out-Null
        }
    }
    [ordered]@{ application = 'Microsoft Word'; version = $word.Version; build = $word.Build; cases = $cases } |
        ConvertTo-Json -Depth 8 | Set-Content -Encoding utf8 $Output
} finally {
    $word.Quit(0)
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($word) | Out-Null
}
