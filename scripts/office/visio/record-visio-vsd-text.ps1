# Captures ordinary binary drawing text and the visible strings reported by desktop Visio.
param([Parameter(Mandatory = $true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
$directory = (New-Item -ItemType Directory -Path $OutputDirectory).FullName
$app = New-Object -ComObject Visio.Application
$doc = $null
try {
	$app.Visible = $false
	$doc = $app.Documents.Add('')
	$page = $doc.Pages.Item(1)
	$i = 0
	foreach ($text in @('', 'abc', "abc`n", "abc`n`n", "`nabc", "a`nb", "`t  abc  ")) {
		$shape = $page.DrawRectangle(1, 2 + $i, 4, 2.5 + $i)
		$shape.Text = $text
		$i++
	}
	$path = Join-Path $directory 'native-text.vsd'
	$doc.SaveAs($path) | Out-Null
	$doc.Close()
	$doc = $null
	$doc = $app.Documents.OpenEx($path, 2)
	$page = $doc.Pages.Item(1)
	$results = @(foreach ($shape in $page.Shapes) {
		[pscustomobject]@{ id = $shape.ID; text = $shape.Text }
	})
	[IO.File]::WriteAllText(
		(Join-Path $directory 'visible-text.json'),
		(ConvertTo-Json -InputObject $results -Compress)
	)
} finally {
	if ($doc) {
		$doc.Saved = $true
		$doc.Close()
	}
	$app.Quit()
}
