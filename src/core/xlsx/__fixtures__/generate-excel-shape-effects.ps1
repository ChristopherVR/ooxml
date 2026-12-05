# Generates excel-shape-effects.xlsx with real Excel: shapes with glow, soft edges, an inner
# shadow, a reflection, a pattern fill, a picture fill and centre, corner and preset (radial and
# path) gradients, then exports Excel's own rendering for comparison: a PDF of the sheet and one
# PNG per shape (Shape.CopyPicture pasted into a chart, Chart.Export). Documented COM only.
# Run: pwsh -File generate-excel-shape-effects.ps1 [-Reference <folder for the PDF and PNGs>]
param([string]$Reference = '')
$ErrorActionPreference = 'Stop'
$out = Join-Path $PSScriptRoot 'excel-shape-effects.xlsx'
$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
function Retry([scriptblock]$Action) {
	for ($i = 0; $i -lt 20; $i++) {
		try { return & $Action } catch [Runtime.InteropServices.COMException] {
			if ($_.Exception.HResult -ne -2147418111) { throw }
			Start-Sleep -Milliseconds 500
		}
	}
	throw 'Excel stayed busy'
}
try {
	$wb = Retry { $excel.Workbooks.Add() }
	$ws = $wb.Worksheets.Item(1)
	$ws.Name = 'Effects'
	$ws.Range('A1').Value2 = 'Shape effects and fills'
	$add = { param($name, $type, $x, $y)
		$s = $ws.Shapes.AddShape($type, $x, $y, 110, 70); $s.Name = $name
		$s.Fill.ForeColor.RGB = 0xC07000; $s.Line.Visible = 0; $s }
	$glow = & $add 'Glow' 1 30 30
	$glow.Glow.Radius = 10; $glow.Glow.Color.RGB = 0x00C0FF; $glow.Glow.Transparency = 0.4
	$soft = & $add 'Soft' 9 190 30
	$soft.SoftEdge.Radius = 10
	$inner = & $add 'Inner' 1 350 30
	$inner.Shadow.Visible = -1; $inner.Shadow.Style = 1; $inner.Shadow.Blur = 8; $inner.Shadow.OffsetX = 4; $inner.Shadow.OffsetY = 4
	$inner.Shadow.ForeColor.RGB = 0; $inner.Shadow.Transparency = 0.4
	$refl = & $add 'Reflection' 5 510 30
	$refl.Reflection.Type = 2
	$pat = & $add 'Pattern' 1 30 190
	$pat.Fill.Patterned(48); $pat.Fill.ForeColor.RGB = 0x404080; $pat.Fill.BackColor.RGB = 0xE0F0FF
	$pic = & $add 'Picture' 1 190 190
	$png = Join-Path $env:TEMP 'excel-shape-effects-picture.png'
	Add-Type -AssemblyName System.Drawing
	$bmp = New-Object System.Drawing.Bitmap 40, 40
	$g = [System.Drawing.Graphics]::FromImage($bmp)
	$g.Clear([System.Drawing.Color]::FromArgb(255, 40, 120, 200))
	$g.FillEllipse([System.Drawing.Brushes]::Gold, 5, 5, 30, 30)
	$g.Dispose(); $bmp.Save($png, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
	$pic.Fill.UserPicture($png)
	$center = & $add 'FromCenter' 1 350 190
	$center.Fill.TwoColorGradient(7, 1); $center.Fill.ForeColor.RGB = 0xFFFFFF; $center.Fill.BackColor.RGB = 0x804000
	$corner = & $add 'FromCorner' 1 510 190
	$corner.Fill.TwoColorGradient(5, 1); $corner.Fill.ForeColor.RGB = 0xFFFFFF; $corner.Fill.BackColor.RGB = 0x008040
	$oval = & $add 'OvalCenter' 9 30 330
	$oval.Fill.TwoColorGradient(7, 1); $oval.Fill.ForeColor.RGB = 0xFFFFFF; $oval.Fill.BackColor.RGB = 0x0000C0
	$preset = & $add 'Preset' 1 190 330
	$preset.Fill.PresetGradient(7, 1, 3)
	if (Test-Path $out) { Remove-Item $out }
	$wb.SaveAs($out, 51)
	if ($Reference) {
		New-Item -ItemType Directory -Force $Reference | Out-Null
		$ws.ExportAsFixedFormat(0, (Join-Path $Reference 'excel-shape-effects.pdf'))
		# A chart pastes the picture only while Excel is shown and the chart is active.
		$excel.Visible = $true
		foreach ($shape in @($ws.Shapes)) {
			$shape.CopyPicture(1, -4147)
			$holder = $ws.ChartObjects().Add(0, 600, $shape.Width + 60, $shape.Height + 80)
			$holder.Chart.ChartArea.Format.Fill.Visible = 0
			$holder.Chart.ChartArea.Format.Line.Visible = 0
			$holder.Activate()
			Retry { $holder.Chart.Paste() } | Out-Null
			[void]$holder.Chart.Export((Join-Path $Reference "$($shape.Name).png"))
			$holder.Delete()
		}
	}
	$wb.Close($false)
} finally {
	$excel.Quit()
	[void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
