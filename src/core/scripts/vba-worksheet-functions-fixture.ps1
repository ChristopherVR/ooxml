# Regenerates the results in vba/__fixtures__/excel-worksheet-functions.json from desktop Excel
# (not run in CI; needs Excel on Windows). The file lists the data sheet and cases (a function
# name and arguments). For each case the script has Excel evaluate the same call as a formula
# over the data sheet, and records the value, the array (rows of values), an error value, and
# whether WorksheetFunction has the member at all. A VBA call to WorksheetFunction raises where
# the formula gives an error value. The script starts its own Excel instance and quits it.
#
#   pwsh -File scripts/vba-worksheet-functions-fixture.ps1
param([string]$File = (Join-Path $PSScriptRoot '..\vba\__fixtures__\excel-worksheet-functions.json'))
$ErrorActionPreference = 'Stop'
$doc = Get-Content -Raw $File | ConvertFrom-Json
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
	$wb = $xl.Workbooks.Add()
	$ws = $wb.Worksheets.Item(1)
	foreach ($p in $doc.data.PSObject.Properties) {
		if ($p.Value -is [string]) { $ws.Range($p.Name).Value2 = $p.Value }
		elseif ($p.Value -is [decimal] -or $p.Value -is [double] -or $p.Value -is [int] -or $p.Value -is [long]) { $ws.Range($p.Name).Value2 = [double]$p.Value }
		else { $ws.Range($p.Name).Formula = '=NA()' }
	}
	$members = @($xl.WorksheetFunction | Get-Member -MemberType Method | ForEach-Object { $_.Name })
	function Format-Literal($a) {
		if ($a -is [string]) { return '"' + $a.Replace('"', '""') + '"' }
		if ($a -is [bool]) { return $a.ToString().ToUpper() }
		return ([double]$a).ToString('R', [cultureinfo]::InvariantCulture)
	}
	function Format-Argument($a) {
		if ($a -is [string] -or $a -is [bool] -or $a -is [decimal] -or $a -is [double] -or $a -is [int] -or $a -is [long]) { return Format-Literal $a }
		if ($a.PSObject.Properties['range']) { return $a.range }
		if ($a.PSObject.Properties['missing']) { return '' }
		# A VBA Empty is a blank cell to a formula: Z99 is never filled.
		if ($a.PSObject.Properties['empty']) { return 'Z99' }
		$rows = @($a.array)
		if ($rows.Count -gt 0 -and $rows[0] -is [System.Array]) {
			return '{' + (($rows | ForEach-Object { (@($_) | ForEach-Object { Format-Literal $_ }) -join ',' }) -join ';') + '}'
		}
		return '{' + ((@($rows) | ForEach-Object { Format-Literal $_ }) -join ',') + '}'
	}
	function ConvertFrom-Result($v) {
		if ($v -is [int] -and $v -lt -2146820000) { return @{ error = $true } }
		return $v
	}
	$results = foreach ($case in $doc.cases) {
		$entry = [ordered]@{ name = $case.name; args = $case.args }
		if ($members -notcontains $case.name) { $entry.result = @{ missing = $true } }
		else {
			$formula = $case.name.Replace('_', '.') + '(' + ((@($case.args) | ForEach-Object { Format-Argument $_ }) -join ',') + ')'
			$value = $ws.Evaluate($formula)
			if ($value -is [System.Array]) {
				$rows = @()
				if ($value.Rank -eq 1) {
					$row = @(); foreach ($x in $value) { $row += , (ConvertFrom-Result $x) }
					$rows += , $row
				} else {
					for ($i = 1; $i -le $value.GetLength(0); $i++) {
						$row = @(); for ($j = 1; $j -le $value.GetLength(1); $j++) { $row += , (ConvertFrom-Result $value[$i, $j]) }
						$rows += , $row
					}
				}
				$entry.result = @{ array = $rows }
			} else { $entry.result = ConvertFrom-Result $value }
		}
		[pscustomobject]$entry
	}
	$doc.cases = @($results)
	[System.IO.File]::WriteAllText($File, ($doc | ConvertTo-Json -Depth 12), (New-Object System.Text.UTF8Encoding($false)))
} finally {
	$wb.Close($false)
	$xl.Quit()
	[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
