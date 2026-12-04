# Measures Workbook.ChangeLink and Workbook.BreakLink with an own Excel instance.
# The committed excel-external-links.xlsx was recorded in a scratch folder, then its paths were rewritten to a neutral folder.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false; $xl.Visible = $false
try {
  foreach ($n in 'srcA','srcB','srcC') {
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1); $ws.Name = 'Data'
    $ws.Range('A1').Value2 = 5; $ws.Range('A2').Value2 = 7; $ws.Range('B1').Value2 = 'hello'
    if ($n -eq 'srcB') { $ws.Range('A1').Value2 = 50 }
    $wb.SaveAs("$Out\$n.xlsx", 51); $wb.Close($false)
  }
  $wb = $xl.Workbooks.Add()
  $ws = $wb.Worksheets.Item(1); $ws.Name = 'Main'
  $ws.Range('A1').Formula = "='$Out\[srcA.xlsx]Data'!`$A`$1"
  $ws.Range('A2').Formula = "='$Out\[srcA.xlsx]Data'!`$A`$2*2"
  $ws.Range('A3').Formula = "='$Out\[srcC.xlsx]Data'!`$B`$1"
  $ws.Range('A4').Formula = "=SUM('$Out\[srcA.xlsx]Data'!`$A`$1:`$A`$2)"
  $wb.Names.Add('LinkedName', "='$Out\[srcA.xlsx]Data'!`$A`$1") | Out-Null
  $ws.Range('B1').Formula = '=LinkedName+1'
  $wb.SaveAs("$Out\main-linked.xlsx", 51)
  $links = $wb.LinkSources(1)
  "LinkSources: " + ($links -join ' | ')
  "Status: " + $wb.LinkInfo($links[0], 1)
  $wb.Close($false)
  # ChangeLink
  $wb = $xl.Workbooks.Open("$Out\main-linked.xlsx", 0)
  $wb.ChangeLink("$Out\srcA.xlsx", "$Out\srcB.xlsx", 1)
  "after ChangeLink A1=" + $wb.Worksheets.Item(1).Range('A1').Value2 + " formula=" + $wb.Worksheets.Item(1).Range('A1').Formula
  "name=" + $wb.Names.Item('LinkedName').RefersTo
  $wb.SaveAs("$Out\main-changed.xlsx", 51); $wb.Close($false)
  # BreakLink
  $wb = $xl.Workbooks.Open("$Out\main-linked.xlsx", 0)
  $wb.BreakLink("$Out\srcA.xlsx", 1)
  $ws = $wb.Worksheets.Item(1)
  foreach ($a in 'A1','A2','A3','A4','B1') { "$a formula=" + $ws.Range($a).Formula + " value=" + $ws.Range($a).Value2 }
  "name=" + $wb.Names.Item('LinkedName').RefersTo
  $wb.SaveAs("$Out\main-broken.xlsx", 51); $wb.Close($false)
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
