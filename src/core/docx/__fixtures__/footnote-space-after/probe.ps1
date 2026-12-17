# Word COM probe: does the space after a footnote's last paragraph count in the note area?
# A 400 x 300 pt page with 50 pt margins (200 pt of body), body and note lines exactly 10 pt,
# compatibility mode 15, one note of `noteLines` lines (line breaks) with `afterPt` space after,
# referenced from body paragraph `lead` of 40 one-line paragraphs.
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$results = @()
try {
  foreach ($widow in @($false, $true)) {
  foreach ($noteLines in 1, 2) {
  foreach ($lead in 1, 15, 16, 17, 18) {
  foreach ($after in 0, 8, 20) {
    $doc = $word.Documents.Add()
    $doc.SetCompatibilityMode(15)
    $ps = $doc.PageSetup
    $ps.PageHeight = 300; $ps.PageWidth = 400
    $ps.TopMargin = 50; $ps.BottomMargin = 50; $ps.LeftMargin = 50; $ps.RightMargin = 50
    $st = $doc.Styles.Item(-1)
    $st.ParagraphFormat.SpaceAfter = 0; $st.ParagraphFormat.SpaceBefore = 0
    $st.ParagraphFormat.LineSpacingRule = 4; $st.ParagraphFormat.LineSpacing = 10
    $st.ParagraphFormat.WidowControl = $widow
    $st.Font.Size = 8
    $fs = $doc.Styles.Item(-30)
    $fs.ParagraphFormat.SpaceAfter = 0
    $fs.ParagraphFormat.LineSpacingRule = 4; $fs.ParagraphFormat.LineSpacing = 10
    $fs.ParagraphFormat.WidowControl = $widow
    $doc.Content.Text = (1..40 | ForEach-Object { "L$_" }) -join "`r"
    $refPara = $doc.Paragraphs.Item($lead)
    $r = $refPara.Range; $r.MoveEnd(1, -1) | Out-Null; $r.Collapse(0)
    $fn = $doc.Footnotes.Add($r)
    $fn.Range.Text = ((1..$noteLines | ForEach-Object { "N$_" }) -join "`v")
    $fn.Range.ParagraphFormat.SpaceAfter = $after
    $doc.Repaginate()
    $name = "w$([int]$widow)-n$noteLines-l$lead-a$after"
    $doc.SaveAs2([string](Join-Path $PSScriptRoot "pdf\$name.pdf"), 17)
    $results += [ordered]@{ name = $name; widowControl = $widow; noteLines = $noteLines; lead = $lead; afterPt = $after }
    $doc.Close(0)
  }}}}
  $build = $word.Build
} finally { $word.Quit() }
[ordered]@{ wordBuild = $build; cases = $results } | ConvertTo-Json -Depth 4
