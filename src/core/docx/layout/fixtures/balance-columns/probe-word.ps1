param([string]$Spec)
# Spec: JSON array of variants; each variant an array of paragraphs {id, lines, pt, before, keepLines, keepNext}
$variants = $Spec | ConvertFrom-Json
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$out = @()
try {
foreach ($v in $variants) {
  $doc = $word.Documents.Add()
  $doc.PageSetup.PageHeight = 842; $doc.PageSetup.PageWidth = 595
  $doc.PageSetup.TopMargin = 72; $doc.PageSetup.BottomMargin = 72
  $st = $doc.Styles.Item(-1)
  $st.Font.Name = 'Arial'; $st.Font.Size = 10
  $st.ParagraphFormat.SpaceAfter = 0; $st.ParagraphFormat.SpaceBefore = 0
  $st.ParagraphFormat.LineSpacingRule = 4; $st.ParagraphFormat.LineSpacing = 14
  $st.ParagraphFormat.WidowControl = 0
  $r = $doc.Content
  $r.Text = 'before'
  $r = $doc.Content; $r.Collapse(0)
  $r.InsertBreak(3) # continuous section break
  $paras = @()
  foreach ($p in $v.paras) {
    $text = (0..($p.lines-1) | ForEach-Object { "$($p.id)-$_" }) -join [char]11
    $r = $doc.Content; $r.Collapse(0)
    $r.InsertAfter($text)
    $r.InsertParagraphAfter()
  }
  $r = $doc.Content; $r.Collapse(0)
  $r.InsertBreak(3)
  $r = $doc.Content; $r.Collapse(0); $r.InsertAfter('after')
  $doc.Sections.Item(2).PageSetup.TextColumns.SetCount(2)
  $doc.Sections.Item(2).PageSetup.TextColumns.Spacing = 36
  if ($v.bandBottom) { $doc.Sections.Item(2).PageSetup.BottomMargin = [float]$v.bandBottom; $doc.Sections.Item(3).PageSetup.BottomMargin = [float]$v.bandBottom }
  # format band paragraphs
  $i = 0
  foreach ($para in $doc.Sections.Item(2).Range.Paragraphs) {
    if ($i -ge $v.paras.Count) { break }
    $p = $v.paras[$i]
    $f = $para.Format
    if ($p.pt) { $f.LineSpacingRule = 4; $f.LineSpacing = [float]$p.pt }
    if ($p.before) { $f.SpaceBefore = [float]$p.before }
    if ($p.keepLines) { $f.KeepTogether = -1 }
    if ($p.keepNext) { $f.KeepWithNext = -1 }
    $i++
  }
  $doc.Repaginate()
  $res = @()
  foreach ($para in $doc.Content.Paragraphs) {
    $t = $para.Range.Text
    $start = $para.Range.Start
    $offs = @(0)
    for ($k = 0; $k -lt $t.Length; $k++) { if ([int][char]$t[$k] -eq 11) { $offs += ($k+1) } }
    foreach ($o in $offs) {
      $c = $doc.Range($start + $o, $start + $o + 1)
      $res += [pscustomobject]@{ text = $c.Text + $t.Substring($o, [Math]::Min(4, $t.Length - $o)); page = $c.Information(3); x = [Math]::Round($c.Information(5),2); y = [Math]::Round($c.Information(6),2) }
    }
  }
  $out += [pscustomobject]@{ name = $v.name; lines = $res }
  $doc.Close(0)
}
} finally { $word.Quit() }
$out | ConvertTo-Json -Depth 5
