# Regenerates the property-revision fixtures with Word 16 through COM (Track Changes on, one edit
# each, then Word's own Accept All and Reject All). Run from this folder; keeps only the files
# the tests read.
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false; $word.DisplayAlerts = 0; $word.UserName = 'Test User'; $word.UserInitials = 'TU'
$out = $PSScriptRoot
$summary = [ordered]@{}
function Save($doc, $name) { $doc.SaveAs2([string](Join-Path $out "$name.docx"), [int]16) }
function Variant($name, [scriptblock]$setup, [scriptblock]$change) {
  $doc = $word.Documents.Add()
  & $setup $doc
  $base = Join-Path $out "$name-base.docx"
  $doc.SaveAs2([string]$base, [int]16); $doc.Close(0)
  $doc = $word.Documents.Open([string]$base)
  $doc.TrackRevisions = $true
  & $change $doc
  $revs = @(); foreach ($r in $doc.Revisions) { $revs += "$($r.Type)|$($r.FormatDescription)" }
  $summary[$name] = $revs
  Save $doc $name; $doc.Close(0)
  foreach ($mode in 'accepted','rejected') {
    $doc = $word.Documents.Open([string](Join-Path $out "$name.docx"))
    if ($mode -eq 'accepted') { $doc.Revisions.AcceptAll() } else { $doc.Revisions.RejectAll() }
    $doc.TrackRevisions = $false
    Save $doc "$name-$mode"; $doc.Close(0)
  }
  Remove-Item $base
}
$table = { param($doc) $doc.Content.Text = 'Before'; $t = $doc.Tables.Add($doc.Paragraphs.Item(1).Range, 2, 2); $t.Cell(1,1).Range.Text = 'A1'; $t.Cell(2,2).Range.Text = 'B2' }
try {
  Variant 'table-style' $table { param($doc) $doc.Tables.Item(1).Style = 'Table Grid' }
  Variant 'cell-shading' $table { param($doc) $doc.Tables.Item(1).Cell(1,1).Shading.BackgroundPatternColor = 65535 }
  Variant 'row-height' $table { param($doc) $r = $doc.Tables.Item(1).Rows.Item(2); $r.HeightRule = 2; $r.Height = 40 }
  Variant 'table-align' $table { param($doc) $doc.Tables.Item(1).Rows.Alignment = 1 }
  Variant 'section-margins' { param($doc) $doc.Content.Text = 'Section text.'; $doc.Sections.Item(1).PageSetup.TextColumns.SetCount(2) } { param($doc) $p = $doc.Sections.Item(1).PageSetup; $p.TopMargin = 100; $p.VerticalAlignment = 1 }
} finally {
  $summary | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (Join-Path $out 'summary.json')
  while ($word.Documents.Count -gt 0) { $word.Documents.Item(1).Close(0) }
  $word.Quit()
}
