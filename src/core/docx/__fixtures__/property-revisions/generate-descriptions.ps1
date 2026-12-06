# Regenerates the describe-*.docx fixtures (Word's FormatDescription wording) with Word 16 COM;
# rename run-format/run-style/para-format/section.docx to describe-*.docx afterwards.
param([string]$Out = "$PSScriptRoot")
$ErrorActionPreference = 'Stop'
function Retry($block) { for ($i = 0; $i -lt 20; $i++) { try { return & $block } catch { if ($_.Exception.HResult -eq -2147418111) { Start-Sleep -Milliseconds 300 } else { throw } } } }
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$word.UserName = 'Test User'
$word.UserInitials = 'TU'
$results = [ordered]@{}
function Dump($doc, $name) {
  $revs = @()
  foreach ($r in $doc.Revisions) {
    $revs += [ordered]@{ type = $r.Type; fmt = $r.FormatDescription; text = $r.Range.Text; start = $r.Range.Start; end = $r.Range.End }
  }
  $path = Join-Path $Out "$name.docx"
  $doc.SaveAs2([string]$path, [int]16)
  $results[$name] = $revs
}
function NewDoc($text) {
  $doc = $word.Documents.Add()
  $doc.Content.Text = $text
  $doc.TrackRevisions = $true
  return $doc
}
try {
  # 1. run formatting twice on the same range
  $doc = NewDoc "Alpha beta gamma delta.`rSecond paragraph here."
  $r = $doc.Range(6, 10); $r.Font.Bold = $true
  $r = $doc.Range(6, 10); $r.Font.Italic = $true
  $r = $doc.Range(8, 16); $r.Font.Size = 14
  $r = $doc.Range(0, 5); $r.Font.Color = 255
  $r = $doc.Range(0, 5); $r.Font.Name = 'Arial'
  $r = $doc.Range(17, 22); $r.HighlightColorIndex = 7
  $r = $doc.Range(17, 22); $r.Font.Underline = 3
  $r = $doc.Range(17, 22); $r.Font.Spacing = 2
  $r = $doc.Range(17, 22); $r.Font.Position = 3
  $r = $doc.Range(17, 22); $r.LanguageID = 1036
  Dump $doc 'run-format'; $doc.Close(0)
  # 2. character style, border, shading
  $doc = NewDoc "Alpha beta gamma delta."
  $r = $doc.Range(0, 5); $r.Style = 'Strong'
  $r = $doc.Range(6, 10); $r.Font.Borders.Enable = $true
  $r = $doc.Range(11, 16); $r.Font.Shading.BackgroundPatternColor = 65535
  $r = $doc.Range(17, 22); $r.Font.SmallCaps = $true; $r.Font.Hidden = $false; $r.Font.Superscript = $true
  Dump $doc 'run-style'; $doc.Close(0)
  # 3. paragraph formatting, style, numbering
  $doc = NewDoc "First paragraph.`rSecond paragraph.`rThird paragraph.`rFourth paragraph."
  $doc.Paragraphs.Item(1).Alignment = 1
  $doc.Paragraphs.Item(1).SpaceAfter = 18
  $doc.Paragraphs.Item(2).Style = 'Heading 1'
  $doc.Paragraphs.Item(3).Range.ListFormat.ApplyBulletDefault()
  $doc.Paragraphs.Item(4).Range.ListFormat.ApplyNumberDefault()
  $doc.Paragraphs.Item(4).LeftIndent = 72
  Dump $doc 'para-format'; $doc.Close(0)
  # 4. section
  $doc = NewDoc "Section text."
  $doc.Sections.Item(1).PageSetup.TopMargin = 108
  $doc.Sections.Item(1).PageSetup.Orientation = 1
  Dump $doc 'section'; $doc.Close(0)
} finally {
  $results | ConvertTo-Json -Depth 6 | Set-Content -Encoding utf8 (Join-Path $Out 'probe.json')
  while ($word.Documents.Count -gt 0) { $word.Documents.Item(1).Close(0) }
  if ($word.Documents.Count -eq 0) { $word.Quit() }
}
