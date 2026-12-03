# Opens a workbook with threaded-comment mentions in Excel 16 (args: input, resaved output), prints the
# threads and counts repair logs. Used to check files the editor saves open without repair.
# Checked with a reply that has an emoji, a line break and a non-ASCII name (UTF-16 offsets held, 12 for the
# mention after "Line one <emoji>" and a line feed) and a comment whose control character was stripped on save.
$ErrorActionPreference='Stop'
$before=@(Get-ChildItem ([IO.Path]::GetTempPath()) -Filter 'error*.xml' -ErrorAction SilentlyContinue|%{$_.FullName})
$x=New-Object -ComObject Excel.Application; $x.Visible=$false; $x.DisplayAlerts=$false
try{
 $wb=$x.Workbooks.Open($args[0])
 $ws=$wb.Worksheets.Item(1)
 foreach($c in $ws.CommentsThreaded){ "{0}: {1}" -f $c.Parent.Address(), $c.Text(); foreach($r in $c.Replies){ "   reply: "+$r.Text() } }
 "caption: "+$x.Caption
 $after=@(Get-ChildItem ([IO.Path]::GetTempPath()) -Filter 'error*.xml' -ErrorAction SilentlyContinue|%{$_.FullName}|?{$before -notcontains $_})
 "repair logs: "+$after.Count
 $wb.SaveAs($args[1],51)
 $wb.Close($false)
}finally{ $x.Quit() }
