<#
.SYNOPSIS
Lists the cells behind Visio's Behavior dialog, as Visio holds them.

.DESCRIPTION
Without -File: draws a rectangle, a line and a group and lists what each cell holds when nothing
sets it, then sets every cell and saves behavior-original.vsdx, to see how Visio writes them. With
-File: lists the cells of all shapes on the first page of that drawing, to check one saved here.
Only documented automation is used; no Visio that was already open is touched.
#>
param([Parameter(Mandatory)][string]$OutputDirectory, [string]$File)
$ErrorActionPreference = 'Stop'
$OutputDirectory = (Resolve-Path $OutputDirectory).Path
$cells = 'NoObjHandles', 'NoCtlHandles', 'NoAlignBox', 'NonPrinting', 'IsDropSource', 'ResizeMode',
'SelectMode', 'DisplayMode', 'IsTextEditTarget', 'IsSnapTarget', 'IsDropTarget'
$app = New-Object -ComObject Visio.InvisibleApp
$doc = $null
function Show-Shape([string]$name, $shape) {
	"${name}: " + (($cells | ForEach-Object { "$_=" + $shape.CellsU($_).ResultIU }) -join ' ')
}
try {
	$app.AlertResponse = 7
	if ($File) {
		$doc = $app.Documents.OpenEx((Resolve-Path $File).Path, 2 + 8 + 128)
		foreach ($shape in $doc.Pages.Item(1).Shapes) {
			Show-Shape "Sheet.$($shape.ID)" $shape
			if ($shape.Type -eq 2) {
				foreach ($member in $shape.Shapes) { Show-Shape "Sheet.$($member.ID)" $member }
			}
		}
		return
	}
	$doc = $app.Documents.Add('')
	$doc.Creator = 'Test User'
	$page = $doc.Pages.Item(1)
	$plain = $page.DrawRectangle(5, 1, 6, 2)
	$line = $page.DrawLine(1, 4, 3, 4)
	$selection = $page.CreateSelection(0)
	$selection.Select($page.DrawRectangle(1, 1, 2, 2), 2)
	$selection.Select($page.DrawRectangle(3, 1, 4, 2), 2)
	$group = $selection.Group()
	Show-Shape 'rectangle' $plain
	Show-Shape 'line' $line
	Show-Shape 'group' $group
	foreach ($name in $cells) {
		$shape = if ($cells.IndexOf($name) -lt 6) { $plain } else { $group }
		$shape.CellsU($name).FormulaU = [string](1 - [Math]::Min(1, $shape.CellsU($name).ResultIU))
	}
	$path = "$OutputDirectory\behavior-original.vsdx"
	if (Test-Path $path) { Remove-Item $path }
	[void]$doc.SaveAs($path)
}
finally {
	if ($doc) { $doc.Saved = $true; $doc.Close() }
	$app.Quit()
	[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
