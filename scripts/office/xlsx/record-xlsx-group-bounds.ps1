# Records the box Excel (COM) counts for a turned shape when grouping: width and height swap for turns
# in [45,135) and [225,315) degrees (expected values of groupingBox in edit/group-drawings.ts).
$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts=$false; $xl.Visible=$false
try {
$wb = $xl.Workbooks.Add(); $ws=$wb.Worksheets.Item(1)
foreach($a in 0,10,30,44,45,46,60,89,90,91,120,134,135,136,180,200,225,270,300,314,315,316,350){
  $r = $ws.Shapes.AddShape(1, 100, 100, 80, 40); $r.Rotation=$a; $r.Name='R'
  $d = $ws.Shapes.AddShape(1, 139, 119, 2, 2); $d.Name='D'
  $g = $ws.Shapes.Range(@('R','D')).Group()
  Write-Output ("rot={0} group L={1} T={2} W={3} H={4}" -f $a, [math]::Round($g.Left,3), [math]::Round($g.Top,3), [math]::Round($g.Width,3), [math]::Round($g.Height,3))
  $g.Delete()
}
$wb.Close($false)
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
