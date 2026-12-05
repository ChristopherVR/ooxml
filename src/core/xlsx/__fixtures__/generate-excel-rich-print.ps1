# Generates excel-rich-print.xlsx with real Excel and, with -Pdf, the PDF Excel prints from it
# (ExportAsFixedFormat). The sheet holds rich-text cells (fonts, sizes, bold, italic, underline,
# double underline, strike, colours, superscript and subscript) unwrapped, wrapped and in each
# horizontal alignment, and header and footer pictures (&G) of a set size next to header text.
# Run: pwsh -File generate-excel-rich-print.ps1 [-Pdf <path>]
param([string]$Pdf)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$png = Join-Path ([IO.Path]::GetTempPath()) 'hf-rich-logo.png'
$bmp = New-Object System.Drawing.Bitmap 60, 30
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.Clear([System.Drawing.Color]::FromArgb(255, 40, 90, 200))
$g.FillRectangle([System.Drawing.Brushes]::Yellow, 0, 0, 30, 15)
$g.Dispose()
$bmp.Save($png, [System.Drawing.Imaging.ImageFormat]::Png)
$bmp.Dispose()
$out = Join-Path $PSScriptRoot 'excel-rich-print.xlsx'

function Invoke-Retry([scriptblock]$Action) {
	for ($i = 0; ; $i++) {
		try { return & $Action } catch {
			if ($i -ge 20 -or $_.Exception.HResult -ne -2147418111) { throw }
			Start-Sleep -Milliseconds 500
		}
	}
}

function Set-Runs($cell, $runs) {
	$cell.Value2 = ($runs | ForEach-Object { $_.Text }) -join ''
	$start = 1
	foreach ($run in $runs) {
		$font = $cell.Characters($start, $run.Text.Length).Font
		foreach ($key in $run.Keys) { if ($key -ne 'Text') { $font.$key = $run[$key] } }
		$start += $run.Text.Length
	}
}

$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
try {
	$wb = Invoke-Retry { $excel.Workbooks.Add() }
	$ws = $wb.Worksheets.Item(1)
	$ws.Name = 'Rich'
	$ws.Columns.Item(1).ColumnWidth = 40
	$ws.Columns.Item(2).ColumnWidth = 18
	Set-Runs $ws.Range('A1') @(
		@{ Text = 'Bold '; Bold = $true },
		@{ Text = 'italic '; Italic = $true },
		@{ Text = 'red '; Color = 255 },
		@{ Text = 'big'; Size = 18 }
	)
	Set-Runs $ws.Range('A2') @(
		@{ Text = 'under '; Underline = 2 },
		@{ Text = 'double '; Underline = -4119 },
		@{ Text = 'strike'; Strikethrough = $true },
		@{ Text = ' Cambria'; Name = 'Cambria' }
	)
	Set-Runs $ws.Range('A3') @(
		@{ Text = 'E = mc' },
		@{ Text = '2'; Superscript = $true },
		@{ Text = ' and H' },
		@{ Text = '2'; Subscript = $true },
		@{ Text = 'O' }
	)
	$ws.Range('A4').HorizontalAlignment = -4108
	Set-Runs $ws.Range('A4') @(@{ Text = 'Centred ' }, @{ Text = 'blue'; Color = 16711680; Bold = $true })
	$ws.Range('A5').HorizontalAlignment = -4152
	Set-Runs $ws.Range('A5') @(@{ Text = 'Right ' }, @{ Text = 'green'; Color = 32768; Italic = $true })
	$ws.Range('B7').WrapText = $true
	Set-Runs $ws.Range('B7') @(
		@{ Text = 'Wrapped rich text that ' },
		@{ Text = 'spans several'; Bold = $true; Color = 192 },
		@{ Text = ' lines of the ' },
		@{ Text = 'cell'; Italic = $true; Size = 14 }
	)
	$ws.Range('A8').WrapText = $true
	$ws.Range('A8').HorizontalAlignment = -4108
	Set-Runs $ws.Range('A8') @(
		@{ Text = "First line`n" },
		@{ Text = 'second'; Bold = $true },
		@{ Text = ' line centred' }
	)
	$ws.Rows.Item(7).AutoFit() | Out-Null
	$ws.Rows.Item(8).AutoFit() | Out-Null
	$ps = $ws.PageSetup
	$ps.LeftHeaderPicture.Filename = $png
	$ps.LeftHeaderPicture.LockAspectRatio = 0
	$ps.LeftHeaderPicture.Width = 72
	$ps.LeftHeaderPicture.Height = 36
	$ps.LeftHeader = '&G'
	$ps.CenterHeader = 'Report &G'
	$ps.CenterHeaderPicture.Filename = $png
	$ps.RightHeader = '&P of &N'
	$ps.RightFooterPicture.Filename = $png
	$ps.RightFooter = '&G'
	if (Test-Path $out) { Remove-Item $out }
	$wb.SaveAs($out, 51)
	if ($Pdf) { $ws.ExportAsFixedFormat(0, $Pdf) }
	$wb.Close($false)
} finally {
	$excel.Quit()
	[void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
