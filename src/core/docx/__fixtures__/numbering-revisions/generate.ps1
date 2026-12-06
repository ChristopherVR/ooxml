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
function NewList() {
  $doc = $word.Documents.Add()
  $doc.Content.Text = "One`rTwo`rThree`rFour"
  $doc.Range().ListFormat.ApplyNumberDefault()
  $doc.TrackRevisions = $true
  return $doc
}
try {
  $doc = NewList; $doc.Paragraphs.Item(2).Range.ListFormat.ListIndent(); Dump $doc 'level'; $doc.Close(0)
  $doc = NewList; $doc.Paragraphs.Item(3).Range.ListFormat.ApplyListTemplate($doc.Paragraphs.Item(3).Range.ListFormat.ListTemplate, $false, 1); Dump $doc 'restart'; $doc.Close(0)
  $doc = NewList; $doc.Paragraphs.Item(2).Range.ListFormat.RemoveNumbers(); Dump $doc 'remove'; $doc.Close(0)
  $doc = NewList; $doc.Paragraphs.Item(1).Range.InsertParagraphBefore(); $doc.Paragraphs.Item(1).Range.InsertBefore('Zero'); Dump $doc 'insert-item'; $doc.Close(0)
  $doc = NewList; $doc.Paragraphs.Item(2).Range.Delete(); Dump $doc 'delete-item'; $doc.Close(0)
  $doc = NewList; $doc.Range().ListFormat.ApplyBulletDefault(); Dump $doc 'to-bullets'; $doc.Close(0)
} finally {
  $results | ConvertTo-Json -Depth 5 | Set-Content (Join-Path $Out 'numbering.json')
  if ($word.Documents.Count -eq 0) { $word.Quit() }
}
param([string]$Out = "$PSScriptRoot")
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$word.UserName = 'Test User'
$word.UserInitials = 'TU'
$results = [ordered]@{}
function Revs($doc) { $revs = @(); foreach ($r in $doc.Revisions) { $revs += [ordered]@{ type = $r.Type; fmt = $r.FormatDescription; text = $r.Range.Text; author = $r.Author } }; return $revs }
try {
  foreach ($name in @('legacy-numbering-change', 'legacy-numbering-ins')) {
    $path = Join-Path $Out "$name.docx"
    $doc = $word.Documents.Open([string]$path, $false, $true)
    $results[$name] = Revs $doc
    $results["$name-listString"] = $doc.Paragraphs.Item(2).Range.ListFormat.ListString
    $doc.Revisions.AcceptAll(); $doc.SaveAs2([string](Join-Path $Out "$name-accepted.docx"), [int]16); $doc.Close(0)
    $doc = $word.Documents.Open([string]$path, $false, $true)
    $doc.Revisions.RejectAll(); $doc.SaveAs2([string](Join-Path $Out "$name-rejected.docx"), [int]16)
    $results["$name-rejected-listString"] = $doc.Paragraphs.Item(2).Range.ListFormat.ListString
    $doc.Close(0)
    $doc = $word.Documents.Open([string]$path, $false, $true)
    $doc.SaveAs2([string](Join-Path $Out "$name-resaved.docx"), [int]16); $doc.Close(0)
  }
} finally {
  $results | ConvertTo-Json -Depth 5 | Set-Content (Join-Path $Out 'legacy.json')
  if ($word.Documents.Count -eq 0) { $word.Quit() }
}
