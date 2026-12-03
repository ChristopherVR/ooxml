$ErrorActionPreference='Continue'
# Records how Excel (COM) groups, nests, turns, flips and ungroups drawings; the numbers are the
# expected values of src/core/xlsx/edit/group-mixed.test.ts. Writes only to the temp folder.
Add-Type -AssemblyName System.Drawing
$dir = Join-Path ([IO.Path]::GetTempPath()) 'xlsx-group-arrange'
New-Item -ItemType Directory -Force $dir | Out-Null
$png = Join-Path $dir 'pic.png'
$bmp = New-Object System.Drawing.Bitmap 40,20
$g = [System.Drawing.Graphics]::FromImage($bmp); $g.Clear([System.Drawing.Color]::Red); $g.Dispose(); $bmp.Save($png); $bmp.Dispose()
$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts=$false; $xl.Visible=$false
function Dump($ws,$label){
  Write-Output "== $label"
  foreach($s in $ws.Shapes){ Write-Output "  $($s.Name) type=$($s.Type) L=$([math]::Round($s.Left,3)) T=$([math]::Round($s.Top,3)) W=$([math]::Round($s.Width,3)) H=$([math]::Round($s.Height,3)) rot=$([math]::Round($s.Rotation,3)) hf=$($s.HorizontalFlip) vf=$($s.VerticalFlip)"
    if($s.Type -eq 6){ foreach($i in 1..$s.GroupItems.Count){ $g=$s.GroupItems.Item($i); Write-Output "     item $($g.Name) type=$($g.Type) L=$([math]::Round($g.Left,3)) T=$([math]::Round($g.Top,3)) W=$([math]::Round($g.Width,3)) H=$([math]::Round($g.Height,3)) rot=$([math]::Round($g.Rotation,3)) hf=$($g.HorizontalFlip) vf=$($g.VerticalFlip)" } } }
}
try {
$wb = $xl.Workbooks.Add(); $ws=$wb.Worksheets.Item(1)
$r = $ws.Shapes.AddShape(1, 100, 50, 80, 40); $r.Name='Rect'; $r.Rotation=20
$o = $ws.Shapes.AddShape(9, 200, 120, 60, 60); $o.Name='Oval'
$p = $ws.Shapes.AddPicture($png, 0, -1, 40, 150, 60, 30); $p.Name='Pic'
$t = $ws.Shapes.AddTextbox(1, 220, 60, 90, 30); $t.Name='Text'; $t.Rotation=15
$ga = $ws.Shapes.Range(@('Rect','Oval','Pic')).Group(); $ga.Name='GA'
Dump $ws 'after GA'
$gb = $ws.Shapes.Range(@('GA','Text')).Group(); $gb.Name='GB'
Dump $ws 'after GB (nested)'
$gb.Rotation = 30
$gb.Flip(0)
Dump $ws 'GB rot30 flipH'
$wb.SaveAs((Join-Path $dir 'grp2.xlsx'), 51)
$gb.Ungroup() | Out-Null
Dump $ws 'after ungroup GB'
$ws.Shapes.Item('GA').Ungroup() | Out-Null
Dump $ws 'after ungroup GA'
# regroup
try { $ws.Shapes.Range(@('Rect','Oval','Pic')).Regroup() | Out-Null } catch { Write-Output "regroup on range failed: $($_.Exception.Message)" }
Dump $ws 'after regroup attempt'
# Single shape and picture: Flip on a rotated drawing negates the rotation (30 reads 330, rot=19800000 flipH=1).
$single = $ws.Shapes.AddShape(1, 20, 200, 80, 40); $single.Name = 'FlipShape'; $single.Rotation = 30; $single.Flip(0)
Write-Output ("FlipShape rotation={0} hflip={1}" -f $single.Rotation, $single.HorizontalFlip)
# Pic comes out of the ungrouped nested group already flipped, so this Flip toggles it back (hflip=0, rot=330).
$picture = $ws.Shapes.Item('Pic'); $picture.Rotation = 30; $picture.Flip(0)
Write-Output ("Pic rotation={0} hflip={1}" -f $picture.Rotation, $picture.HorizontalFlip)
# Excel turns or flips a selection only when every drawing in it can turn (a chart, SmartArt or form control cannot);
# probe1-4 recorded the error for each of those kinds.
$wb.Close($false)
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
