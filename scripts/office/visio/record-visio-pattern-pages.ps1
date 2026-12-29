# Pattern names and line styles taken from shapes and cells on other pages of a drawing.
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'visio-native-pixels.ps1')
$directory = [IO.Path]::GetFullPath($OutputDirectory)
$null = New-Item -ItemType Directory -Force -Path $directory
$base = Join-Path $directory 'pattern-pages-native'

function Set-Cells($Shape, [hashtable]$Cells) {
	foreach ($key in $Cells.Keys) { $Shape.CellsU($key).FormulaForceU = [string]$Cells[$key] }
}

function Set-Outline($Shape, $Rows, [int]$Open) {
	$Shape.DeleteSection(10)
	$Shape.AddSection(10) | Out-Null
	$Shape.AddRow(10, 0, 137) | Out-Null
	for ($r = 0; $r -lt $Rows.Count; $r++) {
		$Shape.AddRow(10, $r + 1, $Rows[$r][0]) | Out-Null
		for ($c = 1; $c -lt $Rows[$r].Count; $c++) {
			$Shape.CellsSRC(10, $r + 1, $c - 1).FormulaForceU = "$($Rows[$r][$c]) in"
		}
	}
	$Shape.CellsSRC(10, 0, 0).FormulaU = [string]$Open
}

$app = New-Object -ComObject Visio.InvisibleApp
$document = $null
try {
	$app.AlertResponse = 7
	$app.EventsEnabled = 0
	$document = $app.Documents.Add('')
	$page = $document.Pages.Item(1)
	$page.NameU = 'Lines'
	Set-Cells $page.PageSheet @{ PageWidth = '7 in'; PageHeight = '5 in' }
	Set-Cells ($page.DrawRectangle(0, 0, 7, 5)) @{ FillForegnd = 1; LinePattern = 0 }
	$ink = $document.Pages.Add()
	$ink.NameU = 'Ink'
	$red = 'RGB(210,35,45)'
	$blue = 'RGB(32,98,185)'
	foreach ($name in @('Peak', 'Crest')) {
		$straight = $name -eq 'Peak'
		$master = $document.Masters.Add()
		$master.NameU = $name
		$master.PatternFlags = if ($straight) { 1 } else { 113 }
		$tile = $master.Open()
		$part = $tile.DrawRectangle(0, 0, 0.5, 0.25)
		if ($straight) {
			Set-Outline $part @(@(138, 0, 0), @(139, 0.25, 0.25), @(139, 0.5, 0)) 1
			Set-Cells $part @{ LineColor = $red; LineWeight = '1.4 pt'; FillPattern = 0 }
		} else {
			Set-Outline $part @(@(138, 0.16, 0.125), @(140, 0.34, 0.125, -0.09), @(139, 0.16, 0.125)) 0
			Set-Cells $part @{ LinePattern = 0; FillForegnd = $red; FillPattern = 1 }
		}
		$tile.Close()
		$sheet = $ink.PageSheet
		$sheet.AddNamedRow(242, $name, 0) | Out-Null
		$sheet.CellsU("User.$name").FormulaU = ('"' + $name + '"')
		$use = 'USE("' + $name + '")'
		$x = if ($straight) { 0.25 } else { 3.75 }
		$width = if ($straight) { '0.14 in' } else { '0.015 in' }
		$source = $ink.DrawLine($x, 4, ($x + 3), 4)
		$source.NameU = "$name source"
		Set-Cells $source @{ LinePattern = $use; LineWeight = $width; LineColor = $blue }
		$copy = $ink.DrawLine($x, 3, ($x + 3), 3)
		Set-Cells $copy @{ LinePattern = "Sheet.$($source.ID)!LinePattern"; LineWeight = $width }
		$other = "Pages[Ink]!Sheet.$($copy.ID)!LinePattern"
		$choices = @($use, $other, "GUARD($other)", "SETATREF($other)", "USE(Pages[Ink]!ThePage!User.$name)")
		foreach ($index in 0..4) {
			$y = 4.6 - $index * 0.94
			$line = $page.DrawLine($x, $y, ($x + 3), $y)
			$line.NameU = "$name $index"
			if (!$straight) { Set-Outline $line @(@(138, 0, 0), @(140, 3, 0, 0.35)) 1 }
			Set-Cells $line @{ LinePattern = $choices[$index]; LineWeight = $width; LineColor = $blue }
		}
		$back = $ink.DrawLine($x, 2, ($x + 3), 2)
		$back.NameU = "$name return"
		Set-Cells $back @{ LinePattern = "Pages[Lines]!Sheet.$($line.ID)!LinePattern"; LineWeight = $width }
	}
	Export-VisioPagePng $app $page "$base.png" 144
	$document.SaveAs("$base.vsdx") | Out-Null
} finally {
	if ($document) { $document.Saved = $true; $document.Close() }
	$app.Quit()
}
