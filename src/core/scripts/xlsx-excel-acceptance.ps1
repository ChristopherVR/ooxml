# Manual acceptance check for the xlsx writer (not run in CI; needs desktop Excel on Windows).
#
#   pwsh -File scripts/xlsx-excel-acceptance.ps1 [-OutDir <folder>] [-SkipBuild] [-Only <names>] [-Describe]
#
# -SkipBuild opens whatever .xlsx files are already in -OutDir (handy for checking a file by hand).
# -Only builds and opens the workbooks whose name holds the text; separate several with |.
# -Describe also writes seen.json (what Excel's object model says of each workbook) and saves each
# workbook from Excel to <OutDir>/saved, which `bun scripts/xlsx-acceptance-reopen.ts <OutDir>`
# loads again and compares with what we wrote.
#
# 1. `bun scripts/xlsx-acceptance-build.ts` writes workbooks with `saveXlsx` (new workbooks,
#    untouched fixtures, edited fixtures).
# 2. Each file is opened in an Excel of the script's own (`xlsx/excel-own-instance.ps1`; an Excel
#    the user has open is left alone). A file fails when Excel would have to repair it (it then
#    refuses to open the file unattended; the repair is run once more to read its log), when a
#    repair log appears in %TEMP%, when the sheet count differs from workbook.xml,
#    or when Excel's tables, charts, hyperlinks, comments or merges differ from manifest.json,
#    or when a cell listed in checks.json (values, formulas, dynamic-array spills of workbooks
#    built through an edit session) differs from what our engine computed.
param(
	[string]$OutDir = (Join-Path ([IO.Path]::GetTempPath()) 'xlsx-excel-acceptance'),
	[switch]$SkipBuild,
	[string]$Only = '',
	[switch]$Describe
)
$ErrorActionPreference = 'Stop'
# Read as plain text, as the build script does (`name-filter.ts`).
$asked = ($Only -split '\|' | ForEach-Object { [regex]::Escape($_) }) -join '|'
. (Join-Path $PSScriptRoot 'xlsx/excel-own-instance.ps1')
. (Join-Path $PSScriptRoot 'xlsx/excel-describe.ps1')
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
if (-not $SkipBuild) {
	if (Test-Path $OutDir) { Get-ChildItem $OutDir -Filter '*.xlsx' | Remove-Item -Force }
	New-Item -ItemType Directory -Force $OutDir | Out-Null
	Push-Location $root
	try {
		& bun scripts/xlsx-acceptance-build.ts $OutDir $Only
		if ($LASTEXITCODE -ne 0) { throw "xlsx-acceptance-build.ts failed ($LASTEXITCODE)" }
	} finally { Pop-Location }
}

$manifestPath = Join-Path $OutDir 'manifest.json'
$manifest = if (Test-Path $manifestPath) { Get-Content -Raw $manifestPath | ConvertFrom-Json } else { $null }
$checksPath = Join-Path $OutDir 'checks.json'
$cellChecks = if (Test-Path $checksPath) { Get-Content -Raw $checksPath | ConvertFrom-Json } else { $null }

# Compares one checks.json entry (value, formula, dynamic-array spill) with what Excel computed.
function Test-CellCheck($wb, $check) {
	$ws = $wb.Worksheets.Item($check.sheet)
	$r = $ws.Range($check.cell)
	$where = "$($check.sheet)!$($check.cell)"
	$out = @()
	if ($null -ne $check.spill) {
		if (-not $r.HasSpill) { $out += "$where has no spill" }
		else {
			$spill = $r.SpillingToRange
			$size = "$($spill.Rows.Count)x$($spill.Columns.Count)"
			$want = "$($check.spill.rows)x$($check.spill.cols)"
			if ($size -ne $want) { $out += "$where spills $size expected $want" }
		}
	}
	if ($null -ne $check.value) {
		$want = $check.value
		$text = [string]$r.Text
		$got = $r.Value2
		if ($want -is [string] -and $want.StartsWith('#')) {
			if ($text -ne $want) { $out += "$where shows '$text' expected $want" }
		} elseif ($want -is [bool]) {
			if ($got -ne $want) { $out += "$where = '$got' expected $want" }
		} elseif ($want -is [string]) {
			if ([string]$got -ne $want) { $out += "$where = '$got' expected '$want'" }
		} else {
			$n = [double]$want
			if (-not ($got -is [double]) -or [math]::Abs($got - $n) -gt 1e-9 * [math]::Max(1, [math]::Abs($n))) {
				$out += "$where = '$got' expected $n"
			}
		}
	}
	if ($null -ne $check.formula -and [string]$r.Formula2 -ne $check.formula) {
		$out += "$where formula '$($r.Formula2)' expected '$($check.formula)'"
	}
	return $out
}

Add-Type -AssemblyName System.IO.Compression.FileSystem
function Get-PackageSheetCount([string]$path) {
	$zip = [IO.Compression.ZipFile]::OpenRead($path)
	try {
		$reader = New-Object IO.StreamReader($zip.GetEntry('xl/workbook.xml').Open())
		$xml = $reader.ReadToEnd()
		$reader.Close()
		return ([regex]::Matches($xml, '<sheet\s')).Count
	} finally { $zip.Dispose() }
}
$own = Start-OwnExcel
$excel = $own.App
Write-Host "Excel $($excel.Version) build $($excel.Build), process $($own.Id)"
$seenModel = [ordered]@{}
$savedDir = Join-Path $OutDir 'saved'
if ($Describe) { New-Item -ItemType Directory -Force $savedDir | Out-Null }
$failures = @()
$results = @()
try {
	foreach ($file in Get-ChildItem $OutDir -Filter '*.xlsx' | Where-Object Name -CMatch $asked | Sort-Object Name) {
		$status = 'ok'
		$detail = ''
		$wb = $null
		try {
			$opened = Open-Checked $excel $file.FullName
			$wb = $opened.Workbook
			$expected = Get-PackageSheetCount $file.FullName
			$count = if ($wb) { $wb.Sheets.Count } else { 0 }
			if ($opened.Status -ne 'ok') {
				$status = $opened.Status
				$detail = $opened.Detail
			} elseif ($count -ne $expected) {
				$status = 'SHEETS'
				$detail = "Excel sees $count sheets, package declares $expected"
			} else {
				$detail = "$count sheet(s)"
				$expect = if ($manifest) { $manifest.($file.Name) } else { $null }
				$problems = @()
				for ($i = 1; $i -le $wb.Worksheets.Count; $i++) {
					$ws = $wb.Worksheets.Item($i)
					$e = $expect | Where-Object { $_.name -eq $ws.Name } | Select-Object -First 1
					if (-not $e) { continue }
					$threaded = 0
					try { $threaded = $ws.CommentsThreaded.Count } catch { $threaded = 0 }
					$merges = 0
					foreach ($cell in $ws.UsedRange.Cells) { if ($cell.MergeCells -and $cell.MergeArea.Cells.Item(1).Address() -eq $cell.Address()) { $merges++ } }
					$seen = [ordered]@{
						tables     = $ws.ListObjects.Count
						charts     = $ws.ChartObjects().Count
						hyperlinks = $ws.Hyperlinks.Count
						comments   = $ws.Comments.Count + $threaded
						merges     = $merges
					}
					$detail += "; $($ws.Name): " + (($seen.Keys | ForEach-Object { "$_=$($seen[$_])" }) -join ' ')
					foreach ($key in $seen.Keys) {
						$want = [int]$e.$key
						# A threaded comment shows up both as a thread and as its legacy note.
						$ok = if ($key -eq 'comments') { $seen[$key] -ge $want } else { $seen[$key] -eq $want }
						if (-not $ok) { $problems += "$($ws.Name).$key=$($seen[$key]) expected $want" }
					}
				}
				# Every PivotTable must survive a refresh in Excel with the cells we wrote.
				for ($i = 1; $i -le $wb.Worksheets.Count; $i++) {
					$ws = $wb.Worksheets.Item($i)
					for ($p = 1; $p -le $ws.PivotTables().Count; $p++) {
						$pt = $ws.PivotTables($p)
						$range = $pt.TableRange2
						$before = @($range.Value2 | ForEach-Object { [string]$_ })
						$address = $range.Address($false, $false)
						$pt.RefreshTable() | Out-Null
						$range = $pt.TableRange2
						$after = @($range.Value2 | ForEach-Object { [string]$_ })
						if ($range.Address($false, $false) -ne $address) { $problems += "$($ws.Name)/$($pt.Name) moved from $address to $($range.Address($false, $false)) on refresh" }
						elseif ($before.Count -ne $after.Count) { $problems += "$($ws.Name)/$($pt.Name) changed size on refresh" }
						else {
							for ($k = 0; $k -lt $before.Count; $k++) {
								$a = $before[$k]; $b = $after[$k]
								$na = 0.0; $nb = 0.0
								$same = ($a -eq $b) -or (([double]::TryParse($a, [ref]$na)) -and ([double]::TryParse($b, [ref]$nb)) -and ([math]::Abs($na - $nb) -le 1e-9 * [math]::Max(1, [math]::Abs($na))))
								if (-not $same) { $problems += "$($ws.Name)/$($pt.Name) cell $($k + 1) '$a' became '$b' on refresh"; break }
							}
						}
					}
				}
				if ($Describe) {
					$seenModel[$file.Name] = Get-WorkbookDescription $wb
					$copy = Join-Path $savedDir $file.Name
					if (Test-Path $copy) { Remove-Item $copy }
					$wb.SaveCopyAs($copy)
				}
				$fileChecks = if ($cellChecks) { $cellChecks.($file.Name) } else { $null }
				foreach ($check in @($fileChecks)) {
					if ($null -eq $check) { continue }
					try { $problems += @(Test-CellCheck $wb $check) } catch { $problems += "$($check.sheet)!$($check.cell): $($_.Exception.Message)" }
				}
				if ($fileChecks) { $detail += "; $(@($fileChecks).Count) cell checks" }
				if ($problems.Count) { $status = 'CONTENT'; $detail = $problems -join '; ' }
			}
		} catch {
			$status = 'FAILED'
			$detail = $_.Exception.Message
		} finally {
			if ($wb) { $wb.Close($false) | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }
		}
		$results += [pscustomobject]@{ File = $file.Name; Status = $status; Detail = $detail }
		if ($status -ne 'ok') { $failures += $file.Name }
	}
} finally {
	$excel = $null
	Stop-OwnExcel $own
}
if ($Describe) { $seenModel | ConvertTo-Json -Depth 12 | Set-Content -Encoding utf8 (Join-Path $OutDir 'seen.json') }
$results | Format-Table -AutoSize -Wrap | Out-String -Width 220 | Write-Host
Write-Host "Workbooks are in $OutDir for inspection."
if ($failures.Count) {
	Write-Host "FAILED: $($failures -join ', ')" -ForegroundColor Red
	exit 1
}
Write-Host "All $($results.Count) workbooks opened in Excel without repair." -ForegroundColor Green
