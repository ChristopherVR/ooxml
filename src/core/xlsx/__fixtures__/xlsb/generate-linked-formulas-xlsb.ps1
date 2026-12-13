# Create an ordinary Excel 16 binary workbook with existing local and three-sheet links.
param([string]$Path = (Join-Path $PSScriptRoot 'linked-formulas.xlsb'))

$ErrorActionPreference = 'Stop'
$Path = [IO.Path]::GetFullPath($Path)
$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
$excel.AutomationSecurity = 3
try {
	$book = $excel.Workbooks.Add(-4167)
	try {
		$summary = $book.Worksheets.Item(1)
		$summary.Name = 'Summary'
		$last = $summary
		foreach ($offset in 0..2) {
			$sheet = $book.Worksheets.Add([Type]::Missing, $last)
			$sheet.Name = @('Jan', 'Feb', 'Mar')[$offset]
			$sheet.Range('B2').Value2 = [double](2 + $offset)
			$sheet.Range('B3').Value2 = [double](5 + $offset)
			$sheet.Range('B4').Value2 = [double](8 + $offset)
			$last = $sheet
		}
		$summary.Range('A1').Formula = '=SUM(Jan:Mar!$B$2)'
		$summary.Range('A2').Formula = '=Jan!$B$2'
		$summary.Range('C4').Value2 = 'Unchanged'
		$excel.CalculateFullRebuild()
		$book.SaveAs($Path, 50)
	} finally {
		$book.Close($false)
	}
} finally {
	$excel.Quit()
	[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}

# Remove machine-specific author properties without editing any workbook records.
$zip = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Update)
try {
	$entry = $zip.GetEntry('docProps/core.xml')
	if ($entry) {
		$stream = $entry.Open()
		try {
			$xml = New-Object Xml.XmlDocument
			$xml.Load($stream)
			foreach ($node in $xml.SelectNodes("/*/*[local-name()='creator' or local-name()='lastModifiedBy']")) {
				$node.InnerText = 'OOXML native fixture'
			}
			$stream.SetLength(0)
			$xml.Save($stream)
		} finally {
			$stream.Dispose()
		}
	}
} finally {
	$zip.Dispose()
}
