# Records what Visio 16 does with small caps, for src/core/text/small-caps.ts (`visioSmallCapsRuns`)
# and the Visio reader and editor.
#
#   pwsh -File scripts/office/visio/record-visio-small-caps.ps1 -Out <absolute directory>
#
# Small caps is `Char.Style` bit 8 (value 8, with 1 bold, 2 italic and 4 underline). `Char.Case` has
# no small-caps value: 3 is kept in the cell but TEXTWIDTH and the PDF, SVG and PNG exports draw it
# as plain text, and under Style 8 the Case (0, 1, 2) changes nothing. TEXTWIDTH of a shape with zero
# margins, less the advance of one space (the paragraph mark), is the text's own width: each
# lowercase letter is its capital's advance at exactly 0.8 of the size (no half-point rounding,
# 5 to 36 pt), spaces, digits, punctuation and capitals keep the full size. The exported PDF holds
# the same: the lowercase letters of "Hello World ab1" at 20 pt as capitals drawn at 15.96 pt (0.8
# of 20.04, the size it quantises to), the rest at 20.04 pt, "H", "W" and "1" among them. Visio runs
# invisibly through COM: no window, no keystrokes, no screen capture. The output is numbers and a PDF.
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$app = New-Object -ComObject Visio.InvisibleApp
$app.AlertResponse = 7
$rows = @()
try {
	$doc = $app.Documents.Add('')
	$page = $doc.Pages.Item(1)
	$shape = $page.DrawRectangle(1, 1, 8, 3)
	$shape.AddNamedRow(242, 'W', 0) | Out-Null   # visSectionUser
	$shape.Cells('User.W').FormulaU = 'TEXTWIDTH(TheText)'
	foreach ($name in 'LeftMargin', 'RightMargin', 'TopMargin', 'BottomMargin') { $shape.Cells($name).FormulaU = '0 pt' }
	foreach ($font in 'Arial', 'Times New Roman', 'Calibri') {
		$shape.Cells('Char.Font').FormulaU = "FONT(`"$font`")"
		foreach ($size in 5, 12, 13.5, 17, 20, 36) {
			$shape.Cells('Char.Size').FormulaU = "$size pt"
			foreach ($text in 'ab cd', 'Hello World', 'abcdefghij', 'ABC def', 'a1b2 c3.d,e') {
				$shape.Text = $text
				foreach ($style in 0, 8) {
					foreach ($case in 0, 1, 2, 3) {
						$shape.Cells('Char.Style').FormulaU = "$style"
						$shape.Cells('Char.Case').FormulaU = "$case"
						$rows += [ordered]@{ font = $font; size = $size; text = $text; style = $style; case = $case; widthPt = $shape.Cells('User.W').ResultIU * 72 }
					}
				}
			}
		}
	}
	$shape.Delete()
	# The exported glyphs: Style 8, Style 0 with Case 3, and Style 0 with Case 1, 20 pt Arial.
	$y = 10
	foreach ($config in @(@(8, 0), @(0, 3), @(0, 1))) {
		$box = $page.DrawRectangle(0.5, $y - 0.9, 6, $y)
		$y -= 1.2
		$box.Text = 'Hello World ab1'
		$box.Cells('Char.Font').FormulaU = 'FONT("Arial")'
		$box.Cells('Char.Size').FormulaU = '20 pt'
		$box.Cells('Char.Style').FormulaU = [string]$config[0]
		$box.Cells('Char.Case').FormulaU = [string]$config[1]
	}
	$doc.ExportAsFixedFormat(1, (Join-Path $Out 'small-caps.pdf'), 0, 0)   # visFixedFormatPDF
	$doc.Saved = $true
	$doc.Close()
} finally {
	$app.Quit()
}
$rows | ConvertTo-Json -Depth 4 | Set-Content -Encoding UTF8 (Join-Path $Out 'small-caps-widths.json')
