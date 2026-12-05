<#
Records how Excel 16 saves text that holds characters XML 1.0 cannot carry (C0 controls other
than tab, line feed and carriage return) and a literal `_x0041_`-shaped sequence, in every
place a workbook keeps user text: cells (shared strings), notes, data validation messages,
table headers, defined name comments, headers and footers, document properties, chart titles
and pivot captions. Documented COM only; the saved package is unzipped next to the output so
the XML can be read.

Usage: pwsh scripts/office/xlsx/record-xlsx-control-chars.ps1 -Out <folder>
#>
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$path = Join-Path (Resolve-Path $Out) 'control-chars.xlsx'
$c1 = [string][char]1; $c1f = [string][char]0x1f; $vt = [string][char]0x0b
$lit = '_x0041_'
$x = New-Object -ComObject Excel.Application
$x.Visible = $false; $x.DisplayAlerts = $false
try {
	$wb = $x.Workbooks.Add()
	$ws = $wb.Worksheets.Item(1)
	$ws.Range('A1').Value2 = "Name${c1}X"
	$ws.Range('B1').Value2 = 'Value'
	$ws.Range('A2').Value2 = "a${c1}b${vt}c${c1f}d $lit e"
	$ws.Range('B2').Value2 = 1
	$ws.Range('A3').Value2 = 'plain'
	$ws.Range('B3').Value2 = 2
	$null = $ws.Range('C1').AddComment("note${c1}text $lit")
	$v = $ws.Range('D1').Validation
	$v.Add(1, 1, 1, '1', '10')
	$v.InputTitle = "t${c1}"; $v.InputMessage = "in${c1}put $lit"
	$v.ErrorTitle = "e${c1}"; $v.ErrorMessage = "er${c1}ror"
	$n = $wb.Names.Add('MyName', '=Sheet1!$A$1')
	$n.Comment = "co${c1}mment $lit"
	$ws.PageSetup.LeftHeader = "he${c1}ad $lit"
	$wb.Title = "ti${c1}tle $lit"
	$ch = $ws.Shapes.AddChart2(-1, 51, 200, 50, 300, 200).Chart
	$ch.SetSourceData($ws.Range('A1:B3'))
	$ch.HasTitle = $true
	$ch.ChartTitle.Text = "ch${c1}art $lit"
	$lo = $ws.ListObjects.Add(1, $ws.Range('F1:G3'), $null, 1)
	$ws.Range('F1').Value2 = "co${c1}l $lit"
	$ws.Range('F2').Value2 = 'x'; $ws.Range('G2').Value2 = 1
	$pc = $wb.PivotCaches().Create(1, $ws.Range('A1:B3'))
	$pt = $pc.CreatePivotTable($ws.Range('J1'), 'Pivot1')
	$pt.PivotFields(1).Orientation = 1
	$df = $pt.AddDataField($pt.PivotFields(2))
	try { $df.Caption = "su${c1}m $lit" } catch { "pivot caption refused: $_" }
	try { $pt.GrandTotalName = "gr${c1}and" } catch { "grand total name refused: $_" }
	$ws.Range('A4').Formula = '="q_x0041_"'
	try { $null = $ws.Range('C3').AddCommentThreaded("th${c1}read $lit") } catch { "threaded comment refused: $($_.Exception.Message)" }
	$null = $ws.Hyperlinks.Add($ws.Range('A6'), 'https://example.com/', '', "tip${c1} $lit", "link${c1} $lit")
	$sh = $ws.Shapes.AddShape(1, 400, 300, 100, 50)
	$sh.TextFrame2.TextRange.Text = "sh${c1}ape $lit"
	$sh.AlternativeText = "al${c1}t $lit"
	# Sheet names take control characters too; rename an empty sheet so no chart formula refers to it
	# (Excel writes such a name raw into c:f and then cannot open its own file).
	$s2 = $wb.Worksheets.Add([Type]::Missing, $ws)
	try { $s2.Name = "sh${c1}eet $lit" } catch { "sheet name refused: $($_.Exception.Message)" }
	if (Test-Path $path) { Remove-Item $path }
	$wb.SaveAs($path, 51)
	$wb.Close($false)
	# Reopen to read back what Excel itself made of its own file.
	$wb = $x.Workbooks.Open($path)
	$ws = $wb.Worksheets.Item(1)
	$read = [ordered]@{
		A2 = $ws.Range('A2').Value2
		note = $ws.Range('C1').Comment.Text()
		input = $ws.Range('D1').Validation.InputMessage
		name = $wb.Names.Item('MyName').Comment
		header = $ws.PageSetup.LeftHeader
		title = $wb.Title
		formula = $ws.Range('A4').Formula
		link = $ws.Range('A6').Value2
		sheet2 = $wb.Worksheets.Item(2).Name
	}
	$read.GetEnumerator() | ForEach-Object { '{0} = {1}' -f $_.Key, (($_.Value.ToCharArray() | ForEach-Object { if ([int]$_ -lt 32) { '<{0:X2}>' -f [int]$_ } else { $_ } }) -join '') }
	$wb.Close($false)
} finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
$dir = Join-Path (Resolve-Path $Out) 'unzipped'
if (Test-Path $dir) { Remove-Item -Recurse -Force $dir }
Expand-Archive -Path $path -DestinationPath $dir
"saved $path"
