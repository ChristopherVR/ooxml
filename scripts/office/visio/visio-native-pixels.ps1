# Helpers for recordings read from a PNG export: dot-source this file.
# A page starts with a blue frame at a known place, which maps drawing inches to pixels.
Add-Type -AssemblyName System.Drawing

# Exports are measured in pixels per inch chosen here; the application's own settings are put back.
function Export-VisioPagePng($Application, $Page, [string]$Path, [int]$PixelsPerInch) {
    $kind = 0; $width = 0.0; $height = 0.0; $units = 0
    $Application.Settings.GetRasterExportResolution([ref]$kind, [ref]$width, [ref]$height, [ref]$units)
    try {
        $Application.Settings.SetRasterExportResolution(3, $PixelsPerInch, $PixelsPerInch, 0)
        $Page.Export($Path)
    } finally {
        if ($kind -eq 3) { $Application.Settings.SetRasterExportResolution($kind, $width, $height, $units) }
        else { $Application.Settings.SetRasterExportResolution($kind) }
    }
}

# The frame: a 0.01 in blue outline 0.05 paper inches inside the page.
function Add-VisioFrame($Page, [double]$Width, [double]$Height, [double]$Scale = 1) {
    $frame = $Page.DrawRectangle(0.05 * $Scale, 0.05 * $Scale, ($Width - 0.05) * $Scale, ($Height - 0.05) * $Scale)
    $frame.CellsU('FillPattern').FormulaU = '0'
    $frame.CellsU('LineColor').FormulaU = 'RGB(0,0,255)'
    $frame.CellsU('LineWeight').FormulaU = '0.01 in'
    $frame.NameU = 'frame'
}

# Pixels as rows of BGRA bytes over white, with the frame's left and bottom edge.
function Read-VisioPng([string]$Path, [double]$PixelsPerInch) {
    $file = [Drawing.Bitmap]::new($Path)
    $bitmap = [Drawing.Bitmap]::new($file.Width, $file.Height, [Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $graphics = [Drawing.Graphics]::FromImage($bitmap)
    $graphics.Clear([Drawing.Color]::White)
    $graphics.DrawImage($file, [Drawing.Rectangle]::new(0, 0, $file.Width, $file.Height))
    $graphics.Dispose(); $file.Dispose()
    $area = [Drawing.Rectangle]::new(0, 0, $bitmap.Width, $bitmap.Height)
    $data = $bitmap.LockBits($area, [Drawing.Imaging.ImageLockMode]::ReadOnly, $bitmap.PixelFormat)
    $bytes = [byte[]]::new($data.Stride * $bitmap.Height)
    [Runtime.InteropServices.Marshal]::Copy($data.Scan0, $bytes, 0, $bytes.Length)
    $bitmap.UnlockBits($data)
    $image = [pscustomobject]@{ bytes = $bytes; stride = $data.Stride; width = $bitmap.Width; height = $bitmap.Height
        ppi = $PixelsPerInch; left = 0; bottom = $bitmap.Height }
    $bitmap.Dispose()
    $blue = { param($x, $y) $i = $y * $image.stride + 4 * $x; $bytes[$i] -gt 200 -and $bytes[$i + 1] -lt 60 -and $bytes[$i + 2] -lt 60 }
    $middle = [int]($image.height / 2)
    while (-not (& $blue $image.left $middle)) { $image.left++ }
    $middle = [int]($image.width / 2)
    while (-not (& $blue $middle ($image.bottom - 1))) { $image.bottom-- }
    $image
}

# Pixel positions of a paper point in inches (y up).
function Get-VisioPixelX($Image, [double]$X) { $Image.left + ($X - 0.045) * $Image.ppi }
function Get-VisioPixelY($Image, [double]$Y) { $Image.bottom - ($Y - 0.045) * $Image.ppi }
