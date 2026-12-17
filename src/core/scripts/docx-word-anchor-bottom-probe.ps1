# Records where desktop Word puts wrapping boxes positioned far below their paragraph near the
# bottom margin (manual; needs desktop Word on Windows, not CI).
#
#   pwsh -File src/core/scripts/docx-word-anchor-bottom-probe.ps1 [-Out <dir>]
#
# Hand-written compatibility-mode-15 documents (Letter, 1 in margins, Courier New 11 pt): filler
# paragraphs push an anchor paragraph down the page, and that paragraph holds one or two text boxes
# (no inner margins, no autofit) positioned from the paragraph, far enough down to pass the bottom
# margin. For every case the source document is written to <dir>/<case>.docx and exported by Word
# to PDF; `docx-word-anchor-bottom-pdf.py` then records Word's layout in <dir>/word-positions.json
# (points from each page's top-left): every box's page and rectangle (box 1 is filled red, box 2
# blue) and the page and top of the anchor paragraph's and the following paragraph's words.
param(
	[string]$Out = (Join-Path (Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)) 'docx/layout/fixtures/anchored-box-bottom-margin'),
	[int]$WaitMinutes = 20
)
$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'docx-word-probe-common.ps1')
New-Item -ItemType Directory -Force $Out | Out-Null

$emu = 12700
function Box([int]$id, [double]$widthPt, [double]$heightPt, [double]$offsetPt, [string]$wrap, [int]$allowOverlap, [double]$xPt = 0) {
	$cx = [int]($widthPt * $emu); $cy = [int]($heightPt * $emu)
	$wrapXml = if ($wrap -eq 'square') { '<wp:wrapSquare wrapText="bothSides"/>' } else { '<wp:wrapTopAndBottom/>' }
	'<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" ' +
	"relativeHeight=`"$($id + 1)`" behindDoc=`"0`" locked=`"0`" layoutInCell=`"1`" allowOverlap=`"$allowOverlap`">" +
	'<wp:simplePos x="0" y="0"/>' +
	"<wp:positionH relativeFrom=`"margin`"><wp:posOffset>$([int]($xPt * $emu))</wp:posOffset></wp:positionH>" +
	"<wp:positionV relativeFrom=`"paragraph`"><wp:posOffset>$([int]($offsetPt * $emu))</wp:posOffset></wp:positionV>" +
	"<wp:extent cx=`"$cx`" cy=`"$cy`"/><wp:effectExtent l=`"0`" t=`"0`" r=`"0`" b=`"0`"/>$wrapXml" +
	"<wp:docPr id=`"$id`" name=`"Box $id`"/><wp:cNvGraphicFramePr/>" +
	'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
	'<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr>' +
	"<a:xfrm><a:off x=`"0`" y=`"0`"/><a:ext cx=`"$cx`" cy=`"$cy`"/></a:xfrm><a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom>" +
	"<a:solidFill><a:srgbClr val=`"$(if ($id -eq 1) { 'FF0000' } else { '0000FF' })`"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr>" +
	"<wps:txbx><w:txbxContent><w:p><w:r><w:t>B$id</w:t></w:r></w:p></w:txbxContent></wps:txbx>" +
	'<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" wrap="square"><a:noAutofit/></wps:bodyPr></wps:wsp>' +
	'</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
}
function Doc([int]$fillers, [string[]]$boxes) {
	$body = ''
	for ($i = 0; $i -lt $fillers; $i++) { $body += Para "filler $i" }
	$body + '<w:p><w:r><w:t>anchor</w:t></w:r>' + ($boxes -join '') + '</w:p>' + (Para 'after')
}

# Body: 72..720 pt. Boxes 300 pt wide in a 468 pt column, so two cannot sit side by side.
$cases = [ordered]@{
	# One box, room below the paragraph for it to end at the bottom margin.
	'one-square'           = Doc 36 @((Box 1 300 80 200 'square' 1))
	'one-top-bottom'       = Doc 36 @((Box 1 300 80 200 'topAndBottom' 1))
	# One box with no room: raised to the margin it would start above the paragraph's bottom.
	'one-square-tight'     = Doc 48 @((Box 1 300 80 200 'square' 1))
	'one-top-bottom-tight' = Doc 48 @((Box 1 300 80 200 'topAndBottom' 1))
	# Two wide boxes from the same anchor and offset that may not overlap: room for both stacked.
	'two-square-fit'       = Doc 36 @((Box 1 300 60 200 'square' 0), (Box 2 300 60 200 'square' 0))
	'two-top-bottom-fit'   = Doc 36 @((Box 1 300 60 200 'topAndBottom' 0), (Box 2 300 60 200 'topAndBottom' 0))
	# The same with no room for both between the paragraph and the bottom margin.
	'two-square-nofit'     = Doc 40 @((Box 1 300 80 200 'square' 0), (Box 2 300 80 200 'square' 0))
	'two-top-bottom-nofit' = Doc 40 @((Box 1 300 80 200 'topAndBottom' 0), (Box 2 300 80 200 'topAndBottom' 0))
	# Allowed to overlap: both may end at the margin.
	'two-square-overlap'   = Doc 40 @((Box 1 300 80 200 'square' 1), (Box 2 300 80 200 'square' 1))
	# Different offsets, no room for both.
	'two-square-offsets'   = Doc 40 @((Box 1 300 80 120 'square' 0), (Box 2 300 80 200 'square' 0))
	# The first box is raised to the margin; the second fits where it is but overlaps the first.
	'two-square-mixed'     = Doc 36 @((Box 1 300 80 200 'square' 0), (Box 2 300 80 60 'square' 0))
	'two-top-bottom-mixed' = Doc 36 @((Box 1 300 80 200 'topAndBottom' 0), (Box 2 300 80 60 'topAndBottom' 0))
}

if ($WaitMinutes -gt 0) { Wait-NoWord $WaitMinutes }
$work = Join-Path ([IO.Path]::GetTempPath()) 'docx-word-anchor-bottom-work'
if (Test-Path $work) { Remove-Item -Recurse -Force $work }
New-Item -ItemType Directory -Force $work | Out-Null
$word = New-Object -ComObject Word.Application
$word.Visible = $false
try {
	Set-Content -Encoding utf8 (Join-Path $work 'word-build.txt') $word.Build
	foreach ($name in $cases.Keys) {
		$source = Join-Path $Out "$name.docx"
		Write-Docx $source $cases[$name] 15 $false $bodySect
		$doc = $word.Documents.Open($source, $false, $true)
		$doc.ExportAsFixedFormat((Join-Path $work "$name.pdf"), 17)
		$doc.Close($false)
	}
} finally { $word.Quit() }
python (Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'docx-word-anchor-bottom-pdf.py') $work (Join-Path $Out 'word-positions.json')
