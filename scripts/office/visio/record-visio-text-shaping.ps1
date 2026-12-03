# Records what Visio's TEXTWIDTH returns for text whose advances change when it is shaped: Arabic
# (joining forms and the lam-alef ligature), Hebrew and Devanagari (conjuncts), in left-to-right and
# right-to-left paragraphs (Para.Flags = 1), in fonts installed on the machine (Amiri, Noto Naskh
# Arabic, Tahoma, David Libre, Nirmala UI). Ground truth for the browser measurer
# (src/ui/src/visio/text-measurer.ts), which adds up one code point at a time.
#
#   pwsh -File scripts/office/visio/record-visio-text-shaping.ps1 -Out <directory>
#
# At 100 pt with zero margins, TEXTWIDTH(TheText) less the advance of one space (the paragraph
# mark) is the text's own width; compare it with the sum of the isolated advances of its code
# points and with the browser's shaped width (see docs/shared/font-loading.md for the result). Visio
# runs invisibly through COM: no window, no keystrokes, no screen capture. The output is JSON
# numbers.
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
function U([int[]]$codes) { -join ($codes | ForEach-Object { [char]$_ }) }
$salam = U 0x633, 0x644, 0x627, 0x645                               # joined Arabic word
$lamAlef = U 0x644, 0x627, 0x644, 0x627                              # lam-alef ligature, twice
$mixed = (U 0x645, 0x631, 0x62D, 0x628, 0x627) + ' ab ' + (U 0x628, 0x643)   # Arabic, Latin, Arabic
$shalom = U 0x5E9, 0x5DC, 0x5D5, 0x5DD                               # Hebrew, no joining
$conjunct = U 0x915, 0x94D, 0x937, 0x924, 0x94D, 0x930                # ksha, tra (Devanagari conjuncts)
$rows = @(
	@('Amiri', $salam), @('Amiri', $lamAlef), @('Amiri', $mixed),
	@('Noto Naskh Arabic', $salam), @('Noto Naskh Arabic', $lamAlef),
	@('Tahoma', $salam), @('Tahoma', $lamAlef),
	@('David Libre', $shalom),
	@('Nirmala UI', $conjunct)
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
	foreach ($rtl in 0, 1) {
		$shape.Cells('Para.Flags').FormulaU = "$rtl"
		foreach ($row in $rows) {
			$shape.Cells('Char.Font').FormulaU = "FONT(`"$($row[0])`")"
			$shape.Text = $row[1]
			$width = $shape.Cells('User.W').ResultIU * 72
			$shape.Text = ' '
			$space = $shape.Cells('User.W').ResultIU * 72
			$result += [ordered]@{
				font = $row[0]; rtl = $rtl; codePoints = @($row[1].ToCharArray() | ForEach-Object { [int]$_ })
				widthPt = $width; spaceOnlyPt = $space
			}
		}
	}
	$doc.Saved = $true
	$doc.Close()
} finally {
	$app.Quit()
}
$result | ConvertTo-Json -Depth 4 | Set-Content -Encoding UTF8 (Join-Path $Out 'text-shaping.json')

# Wrapped heights: the same Arabic and mixed text in a left-to-right and a right-to-left paragraph,
# with and without indents, at several wrap widths. Equal numbers show the direction does not
# change how Visio breaks lines for TEXTHEIGHT.
$long = (($salam, $mixed, $lamAlef, $salam, $mixed) -join ' ')
$app = New-Object -ComObject Visio.InvisibleApp
$app.AlertResponse = 7
$heights = @()
try {
	$doc = $app.Documents.Add('')
	$shape = $doc.Pages.Item(1).DrawRectangle(1, 1, 3, 2)
	$shape.AddNamedRow(242, 'H', 0) | Out-Null
	foreach ($name in 'LeftMargin', 'RightMargin', 'TopMargin', 'BottomMargin') { $shape.Cells($name).FormulaU = '0 pt' }
	$shape.Cells('Char.Size').FormulaU = '18 pt'
	$shape.Cells('Char.Font').FormulaU = 'FONT("Amiri")'
	$shape.Text = $long
	foreach ($rtl in 0, 1) {
		$shape.Cells('Para.Flags').FormulaU = "$rtl"
		foreach ($indent in @(@(0, 0), @(0.3, 0.1))) {
			$shape.Cells('Para.IndLeft').FormulaU = "$($indent[0]) in"
			$shape.Cells('Para.IndRight').FormulaU = "$($indent[1]) in"
			foreach ($w in 1.5, 2.5, 4) {
				$shape.Cells('User.H').FormulaU = "TEXTHEIGHT(TheText,$w in)"
				$heights += [ordered]@{ rtl = $rtl; indentLeftIn = $indent[0]; indentRightIn = $indent[1]; wrapIn = $w; heightIn = $shape.Cells('User.H').ResultIU }
			}
		}
	}
	$doc.Saved = $true
	$doc.Close()
} finally {
	$app.Quit()
}
$heights | ConvertTo-Json -Depth 4 | Set-Content -Encoding UTF8 (Join-Path $Out 'text-shaping-heights.json')
