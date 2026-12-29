# Owned native references for the height of lines that begin with a bullet of the user's own: three
# paragraphs of one letter at 24 pt and 100% line spacing for each case, and a PNG export at 300 dpi
# to measure them in (`bullet-line-height-native.md`).
param([Parameter(Mandatory = $true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $OutputDirectory | Out-Null
$out = (Resolve-Path $OutputDirectory).Path
$cases = @(
	@{ font = 'Arial'; bullet = [char]0x4e2d }, @{ font = 'Arial'; bullet = [char]0x30fb },
	@{ font = 'Arial'; bullet = [char]0xac00 }, @{ font = 'Arial'; bullet = [char]0x4e2d; asian = 'Microsoft YaHei' },
	@{ font = 'Times New Roman'; bullet = [char]0x4e2d }, @{ font = 'Times New Roman'; bullet = [char]0xac00 },
	@{ font = 'Times New Roman'; bullet = '-'; style = 1 }, @{ font = 'Verdana'; bullet = [char]0x30fb },
	@{ font = 'MS PGothic'; bullet = [char]0x4e2d }, @{ font = 'MS PGothic'; bullet = [char]0xac00 },
	@{ font = 'Arial'; bullet = '-'; bulletFont = 'Yu Gothic' }, @{ font = 'Arial'; bullet = '-' }
)
$app = New-Object -ComObject Visio.InvisibleApp
$document = $null
try {
	$app.AlertResponse = 7
	$app.EventsEnabled = 0
	$document = $app.Documents.Add('')
	$page = $document.Pages.Item(1)
	$page.PageSheet.CellsU('PageWidth').FormulaU = '12 in'
	$page.PageSheet.CellsU('PageHeight').FormulaU = '6 in'
	# Gives the export the size of the page.
	$frame = $page.DrawRectangle(0, 0, 12, 6)
	$frame.CellsU('LineColor').FormulaU = 'RGB(230,230,230)'
	for ($index = 0; $index -lt $cases.Count; $index++) {
		$case = $cases[$index]
		$left = ($index % 4) * 3 + 0.5
		$top = 5.5 - [math]::Floor($index / 4) * 2
		$shape = $page.DrawRectangle($left, $top - 1.5, $left + 2, $top)
		$shape.NameU = "Case $($index + 1)"
		$shape.Text = "H`nH`nH"
		$cells = @{
			LinePattern = '0'; FillPattern = '0'; VerticalAlign = '0'
			LeftMargin = '0'; RightMargin = '0'; TopMargin = '0'; BottomMargin = '0'
			'Char.Font' = "FONT(`"$($case.font)`")"; 'Char.Size' = '24 pt'; 'Char.Style' = "$([int]$case.style)"
			'Para.HorzAlign' = '0'; 'Para.SpLine' = '-100%'; 'Para.IndLeft' = '1 in'; 'Para.IndFirst' = '-1 in'
			'Para.Bullet' = '1'; 'Para.BulletStr' = "`"$($case.bullet)`""
		}
		if ($case.asian) { $cells['Char.AsianFont'] = "FONT(`"$($case.asian)`")" }
		if ($case.bulletFont) { $cells['Para.BulletFont'] = "FONT(`"$($case.bulletFont)`")" }
		foreach ($name in $cells.Keys) { $shape.CellsU($name).FormulaU = $cells[$name] }
	}
	$document.SaveAs((Join-Path $out 'bullet-own-character-native.vsdx')) | Out-Null
	$app.Settings.SetRasterExportResolution(3, 300, 300, 0)
	$page.Export((Join-Path $out 'bullets.png'))
}
finally {
	if ($document) { $document.Saved = $true; $document.Close() }
	$app.Quit()
	[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
}
"Recorded $($cases.Count) cases in $out."
