# Records how large PowerPoint 16 draws a bullet with an absolute size (a:buSzPts 2000, 20 pt)
# before 12 pt and 32 pt text, by saving the slide as PDF (documented SaveAs, ppSaveAsPDF = 32):
# the page is the slide in points, so the font size of the bullet's text-showing operator is its
# drawn size. Recorded 2026-11-29: 20.04 pt for both, the text 12 pt and 32.04 pt. The deck is one
# text box with two paragraphs (`<a:buSzPts val="2000"/><a:buFont typeface="Arial"/>`,
# `<a:buChar char="&#8226;"/>`, Arial runs of sz 1200 and 3200).
#
#   pwsh -File scripts/office/pptx/record-pptx-bullet-size.ps1 -Deck <deck.pptx> -Pdf <out.pdf>
param([Parameter(Mandatory = $true)][string]$Deck, [Parameter(Mandatory = $true)][string]$Pdf)
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject PowerPoint.Application
try {
	$presentation = $app.Presentations.Open($Deck, $true, $false, $false)
	$presentation.SaveAs($Pdf, 32)
	$presentation.Close()
} finally {
	$app.Quit()
}
