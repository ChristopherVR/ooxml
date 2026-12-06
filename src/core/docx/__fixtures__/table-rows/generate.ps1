param([string]$Out = "$PSScriptRoot")
$ErrorActionPreference = 'Stop'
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
function NewTable() {
  $doc = $word.Documents.Add()
  $doc.Content.Text = "Before"
  $t = $doc.Tables.Add($doc.Paragraphs.Item(1).Range, 3, 3)
  for ($r = 1; $r -le 3; $r++) { for ($c = 1; $c -le 3; $c++) { $t.Cell($r, $c).Range.Text = "R$r" + "C$c" } }
  $doc.TrackRevisions = $true
  return $doc
}
try {
  $doc = NewTable; $doc.Tables.Item(1).Rows.Add($doc.Tables.Item(1).Rows.Item(2)) | Out-Null; Dump $doc 'row-insert-above'; $doc.Close(0)
  $doc = NewTable; $doc.Tables.Item(1).Rows.Add() | Out-Null; Dump $doc 'row-insert-end'; $doc.Close(0)
  $doc = NewTable; $doc.Tables.Item(1).Rows.Item(2).Delete(); Dump $doc 'row-delete'; $doc.Close(0)
  $doc = NewTable; $doc.Tables.Item(1).Columns.Add($doc.Tables.Item(1).Columns.Item(2)) | Out-Null; Dump $doc 'col-insert'; $doc.Close(0)
  $doc = NewTable; $doc.Tables.Item(1).Columns.Item(2).Delete(); Dump $doc 'col-delete'; $doc.Close(0)
  $doc = NewTable; $doc.Tables.Item(1).Rows.Item(2).Delete(); $doc.Tables.Item(1).Rows.Item(2).Delete(); Dump $doc 'row-delete-twice'; $doc.Close(0)
  $doc = NewTable; $doc.Tables.Item(1).Rows.Add($doc.Tables.Item(1).Rows.Item(2)) | Out-Null; $doc.Revisions.RejectAll(); Dump $doc 'row-insert-rejected'; $doc.Close(0)
  $doc = NewTable; $doc.Tables.Item(1).Rows.Item(2).Delete(); $doc.Revisions.RejectAll(); Dump $doc 'row-delete-rejected'; $doc.Close(0)
  $doc = NewTable; $doc.Tables.Item(1).Rows.Item(2).Delete(); $doc.Revisions.AcceptAll(); Dump $doc 'row-delete-accepted'; $doc.Close(0)
} finally {
  $results | ConvertTo-Json -Depth 5 | Set-Content (Join-Path $Out 'rows.json')
  if ($word.Documents.Count -eq 0) { $word.Quit() }
}
