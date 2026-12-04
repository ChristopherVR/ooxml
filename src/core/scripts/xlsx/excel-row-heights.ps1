# Measures Excel's automatic row heights per font family and face through its COM object model
# (Windows, real Excel, manual): one cell per size holding "Xg|" in the family and face (regular,
# bold, italic, bold italic through Font.Bold and Font.Italic), Rows(n).AutoFit, then
# Rows(n).RowHeight. The Normal style is set to 1 pt so the sheet's default height does not floor
# the small sizes, and every family and face gets its own workbook to stay below Excel's limit on
# distinct fonts. The heights are in points at the screen's dpi, which the output records; feed
# the file to make-row-line-heights.py. Excel is quit when the script ends, even on failure.
#
#   pwsh src/core/scripts/xlsx/excel-row-heights.ps1 -Out rows.tsv
param(
	[Parameter(Mandatory = $true)][string]$Out,
	[string[]]$Families = @(
		'Calibri', 'Arial', 'Times New Roman', 'Verdana', 'Tahoma', 'Cambria', 'Segoe UI',
		'Courier New', 'Georgia', 'Century Gothic', 'Garamond', 'Trebuchet MS', 'Aptos',
		'Aptos Narrow', 'Aptos Display', 'Consolas', 'Lucida Console', 'Comic Sans MS', 'Impact',
		'Palatino Linotype', 'Book Antiqua', 'Franklin Gothic Medium', 'Arial Narrow', 'Arial Black',
		'Microsoft Sans Serif', 'Lucida Sans Unicode', 'Century', 'Bookman Old Style'
	),
	# Half points from 4 to 72 pt: every whole pixel em from 8 to 144 at 144 dpi.
	[double[]]$Sizes = ((8..144) | ForEach-Object { $_ / 2 }),
	[ValidateSet('regular', 'bold', 'italic', 'bold italic')]
	[string[]]$Faces = @('regular', 'bold', 'italic', 'bold italic')
)

# Excel lays rows out at the system dpi (the display scale at sign-in).
$metrics = Get-ItemProperty 'HKCU:\Control Panel\Desktop\WindowMetrics' -ErrorAction SilentlyContinue
$dpi = if ($metrics.AppliedDPI) { $metrics.AppliedDPI } else { 96 }
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.ScreenUpdating = $false
$lines = New-Object System.Collections.Generic.List[string]
$lines.Add("# dpi`t$dpi")
$lines.Add("family`tface`tsize`theight")
try {
	foreach ($family in $Families) {
		foreach ($face in $Faces) {
			$book = $excel.Workbooks.Add()
			try {
				$book.Styles.Item('Normal').Font.Size = 1
				$sheet = $book.Worksheets.Item(1)
				$row = 1
				foreach ($size in $Sizes) {
					$cell = $sheet.Cells.Item($row, 1)
					$cell.Value2 = 'Xg|'
					$cell.Font.Name = $family
					$cell.Font.Size = $size
					$cell.Font.Bold = $face -like '*bold*'
					$cell.Font.Italic = $face -like '*italic*'
					[void]$sheet.Rows.Item($row).AutoFit()
					$lines.Add("$family`t$face`t$size`t$($sheet.Rows.Item($row).RowHeight)")
					$row++
				}
			} finally {
				$book.Close($false)
			}
		}
	}
} finally {
	$excel.Quit()
	[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
	# Drop the remaining COM references so EXCEL.EXE exits with the script.
	[GC]::Collect()
	[GC]::WaitForPendingFinalizers()
}
$lines | Set-Content -Path $Out -Encoding utf8
