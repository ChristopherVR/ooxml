# Measures the line Word gives a symbol the run's font has no glyph for, per base font
# (manual; needs desktop Word on Windows, not CI).
#
#   pwsh -File src/core/scripts/docx-word-symbol-fallback-probe.ps1 [-Out <file.json>] [-Pdf <file.pdf>] [-NoWait]
#
# One document of case paragraphs (kept on one page) of five lines, each a run in the base font
# holding "Ab" and the symbol, split by line breaks, so a quarter of the distance between the tops
# of the first and last lines (Range.Information) is the case's line height. The "Ab" case of each
# font and size is its own line; a symbol case taller than that took a fallback face's line.
# Three ways to name the base font: `ascii` (w:ascii, w:hAnsi, w:cs on the run), `ea` (w:eastAsia
# too) and `inherit` (no w:rFonts on the run: the document default, Courier New, as in the content
# control probe's `symcourier`). The fonts are the Office fonts Calibri, Arial, Times New Roman,
# Cambria, Courier New and Consolas and a name Word does not know; the sizes 11 and 36 pt.
# The result is committed as src/core/docx/__fixtures__/word-symbol-fallback/line-probe.json.
param(
	[string]$Out = (Join-Path (Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)) 'docx/__fixtures__/word-symbol-fallback/line-probe.json'),
	# Also export Word's PDF of the document, whose fonts show the face each symbol is drawn in.
	[string]$Pdf = '',
	[int]$WaitMinutes = 20,
	[switch]$NoWait
)
$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'docx-word-probe-common.ps1')
New-Item -ItemType Directory -Force (Split-Path -Parent $Out) | Out-Null
$work = Join-Path ([IO.Path]::GetTempPath()) 'docx-word-symbol-fallback-work'
New-Item -ItemType Directory -Force $work | Out-Null
if (-not $NoWait) { Wait-NoWord $WaitMinutes }

$fonts = @('Calibri', 'Arial', 'Times New Roman', 'Cambria', 'Courier New', 'Consolas', 'Zzyzx Unknown')
# Miscellaneous Symbols and Dingbats, then arrows, operators, technical, enclosed, box, shapes,
# then Miscellaneous Symbols and Arrows.
$chars = @(0x2612, 0x2605, 0x263A, 0x2666, 0x2713, 0x27A2, 0x21D2, 0x2204, 0x2300, 0x232B, 0x2460,
	0x2474, 0x2501, 0x25A0, 0x25BA, 0x25C6, 0x2B00, 0x2B06)
$sizes = @(11, 36)
$cases = @()
foreach ($size in $sizes) {
	foreach ($mode in @('ascii', 'ea', 'inherit')) {
		foreach ($font in $(if ($mode -eq 'inherit') { @('Courier New') } else { $fonts })) {
			$cases += [ordered]@{ size = $size; mode = $mode; font = $font; char = '' }
			foreach ($c in $chars) { $cases += [ordered]@{ size = $size; mode = $mode; font = $font; char = ('{0:X4}' -f $c) } }
		}
	}
}
$body = ''
foreach ($case in $cases) {
	$f = $case.font
	$ea = if ($case.mode -eq 'ea') { " w:eastAsia=`"$f`"" } else { '' }
	$text = 'Ab' + $(if ($case.char) { [string][char][Convert]::ToInt32($case.char, 16) } else { '' })
	$rFonts = if ($case.mode -eq 'inherit') { '' } else { "<w:rFonts w:ascii=`"$f`" w:hAnsi=`"$f`" w:cs=`"$f`"$ea/>" }
	$rPr = "<w:rPr>$rFonts<w:sz w:val=`"$(2 * $case.size)`"/></w:rPr>"
	$lines = (@(1..5) | ForEach-Object { "<w:t>$text</w:t>" }) -join '<w:br/>'
	$body += "<w:p><w:pPr><w:keepLines/></w:pPr><w:r>$rPr$lines</w:r></w:p>"
}

$rows = @()
$build = ''
$word = $null
try {
	$word = New-Object -ComObject Word.Application
	$word.Visible = $false; $word.DisplayAlerts = 0; $build = [string]$word.Build
	$path = Join-Path $work 'symbols.docx'
	Write-Docx $path $body 15 $false $bodySect
	$doc = $word.Documents.Open($path, $false, $true)
	try {
		$doc.Repaginate()
		foreach ($p in $doc.Paragraphs) {
			$r = $p.Range
			$first = $doc.Range($r.Start, $r.Start)
			$last = ([string]$r.Text).LastIndexOf([char]11) + 1
			$fifth = $doc.Range($r.Start + $last, $r.Start + $last)
			$rows += [Math]::Round(([double]$fifth.Information(6) - [double]$first.Information(6)) / 4, 3)
		}
		if ($Pdf) { $doc.ExportAsFixedFormat($Pdf, 17) }
	} finally { $doc.Close(0) }
} finally {
	if ($word) { try { $word.Quit(0) } catch { } }
}
$results = @()
for ($i = 0; $i -lt $cases.Count; $i++) {
	$results += [ordered]@{ size = $cases[$i].size; mode = $cases[$i].mode; font = $cases[$i].font; char = $cases[$i].char; height = $rows[$i] }
}
$os = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion')
@{ word = $build; windows = "$($os.CurrentMajorVersionNumber).$($os.CurrentMinorVersionNumber).$($os.CurrentBuildNumber)"; cases = $results } | ConvertTo-Json -Depth 6 -Compress | Set-Content -Encoding utf8 $Out
"wrote $Out ($($results.Count) cases)"
