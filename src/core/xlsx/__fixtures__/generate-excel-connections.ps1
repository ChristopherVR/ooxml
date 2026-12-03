param([string]$Out = "D:\Development\ooxml-xlsx-parity-2026-12-04\analysis-connections\data")
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false; $xl.Visible = $false
try {
  Set-Content "$Out\people.csv" "Name,Age`nAnn,31`nBob,42" -Encoding ASCII
  $wb = $xl.Workbooks.Add()
  $ws = $wb.Worksheets.Item(1); $ws.Name = 'Sheet1'
  $qt = $ws.QueryTables.Add("TEXT;$Out\people.csv", $ws.Range('A1'))
  $qt.TextFileParseType = 1; $qt.TextFileCommaDelimiter = $true; $qt.Name = 'people'
  $qt.FieldNames = $true; $qt.AdjustColumnWidth = $true; $qt.PreserveFormatting = $true
  $qt.Refresh($false) | Out-Null
  $c = $wb.Connections.Item(1)
  "conn: " + $c.Name + " type=" + $c.Type
  $wb.SaveAs("$Out\conn-text.xlsx", 51)
  # edit properties
  $qt.RefreshOnFileOpen = $true; $qt.RefreshPeriod = 15; $qt.FillAdjacentFormulas = $true; $qt.PreserveFormatting = $false
  try { $c.Description = "My description" } catch { "desc fail" }
  $qt.BackgroundQuery = $false
  $wb.SaveAs("$Out\conn-text-edited.xlsx", 51)
  $c.Delete()
  "queryTables after delete: " + $ws.QueryTables.Count
  "A2=" + $ws.Range('A2').Value2
  $wb.SaveAs("$Out\conn-text-deleted.xlsx", 51)
  $wb.Close($false)
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
