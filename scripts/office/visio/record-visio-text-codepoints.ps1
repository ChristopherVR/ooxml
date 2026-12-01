# Records what Visio's TEXTWIDTH returns for text whose width depends on how it is added up:
# kerned pairs, ligatures, Greek, Cyrillic, combining marks and a character outside the BMP, in
# free fonts installed on the machine (Noto Serif, DejaVu Sans). Ground truth for the browser
# measurer (src/ui/src/visio/text-measurer.ts), which adds up one code point at a time.
#
#   pwsh -File scripts/office/visio/record-visio-text-codepoints.ps1 -Out <directory>
#
# At 100 pt with zero margins, TEXTWIDTH(TheText) less the advance of one space (the paragraph
# mark) is the text's own width; compare it with the sum of the font's advances per code point
# (its hmtx table, for example with fontTools). Recorded 2026-11-29 with Visio 16: every row
# matched that sum within 0.005 pt (the per-line constant record-visio-glyph-advances.ps1 finds).
# Visio runs invisibly through COM: no window, no keystrokes, no screen capture. The output is
# JSON numbers.
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$acute = [string][char]0x301
$diaeresis = [string][char]0x308
$grin = [char]::ConvertFromUtf32(0x1F600)
$rows = @(
	@('Noto Serif', 'AVAVAV'),
	@('Noto Serif', 'WAVE To AV'),
	@('Noto Serif', 'fifififl'),
	@('Noto Serif', 'office'),
	@('Noto Serif', ([string][char]0x391 + [char]0x392 + [char]0x393 + [char]0x394 + ' ' + [char]0x3A9)),
	@('Noto Serif', ([string][char]0x41F + [char]0x440 + [char]0x438 + [char]0x432 + [char]0x435 + [char]0x442)),
	@('Noto Serif', ('e' + $acute + 'e' + $acute + 'e' + $acute)),
	@('Noto Serif', ([string][char]0xE9 + [char]0xE9 + [char]0xE9)),
	@('Noto Serif', 'eee'),
	@('Noto Serif', ('a' + $diaeresis + 'o' + $diaeresis + 'u' + $diaeresis)),
	@('DejaVu Sans', ($grin + $grin)),
	@('DejaVu Sans', 'AVAVAV'),
	@('DejaVu Sans', ('e' + $acute + 'e' + $acute + 'e' + $acute))
)
$app = New-Object -ComObject Visio.InvisibleApp
$app.AlertResponse = 7
$result = @()
try {
	$doc = $app.Documents.Add('')
	$shape = $doc.Pages.Item(1).DrawRectangle(1, 1, 3, 2)
	$shape.AddNamedRow(242, 'W', 0) | Out-Null   # visSectionUser
	$shape.Cells('User.W').FormulaU = 'TEXTWIDTH(TheText)'
	foreach ($name in 'LeftMargin', 'RightMargin', 'TopMargin', 'BottomMargin') { $shape.Cells($name).FormulaU = '0 pt' }
	$shape.Cells('Char.Size').FormulaU = '100 pt'
	foreach ($row in $rows) {
		$shape.Cells('Char.Font').FormulaU = "FONT(`"$($row[0])`")"
		$shape.Text = $row[1]
		$width = $shape.Cells('User.W').ResultIU * 72
		$shape.Text = ' '
		$space = $shape.Cells('User.W').ResultIU * 72
		$result += [ordered]@{ font = $row[0]; text = $row[1]; widthPt = $width; spaceOnlyPt = $space }
	}
	$doc.Saved = $true
	$doc.Close()
} finally {
	$app.Quit()
}
$result | ConvertTo-Json -Depth 4 | Set-Content -Encoding UTF8 (Join-Path $Out 'text-codepoints.json')
