# Windows PowerShell 5.1 never comes back from opening the second drawing.
#Requires -Version 7
# Glow, reflection and soft edges set on a group, on its members and on both, as PNG exports of a
# drawing this script makes. The same cases are drawn once per effect, one page each; the page `mixed`
# has several effects at once and other special cases, and `more` shadows, bevels, turned and thin members. A second drawing has the effects of a theme.
# A third, of its own with `-Only edges`, has the shadows of soft edges and of reflections, groups that
# do not show themselves, turned groups and glows inside each other.
# Uses an invisible Visio instance of its own.
param(
    [string]$OutputDirectory = (Join-Path $env:TEMP ('visio-group-effects-' + [guid]::NewGuid())),
    [int]$PixelsPerInch = 96,
    [ValidateSet('effects', 'theme', 'edges')][string[]]$Only = @('effects', 'theme', 'edges'),
    # Its theme has a glow in format 2 and a reflection in format 4.
    [string]$ThemeDrawing = (Join-Path $PSScriptRoot '../../../src/core/visio/__fixtures__/theme-paint-native.vsdx')
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'visio-native-pixels.ps1')
New-Item -ItemType Directory -Force $OutputDirectory | Out-Null
$OutputDirectory = (Resolve-Path $OutputDirectory).Path
$inch = [cultureinfo]::InvariantCulture
$columns = 5; $cell = 3
$ThemeDrawing = (Resolve-Path $ThemeDrawing).Path

# A picture with a clear half: only its opaque half can glow.
$picture = Join-Path $OutputDirectory 'picture.png'
$bitmap = [Drawing.Bitmap]::new(40, 40, [Drawing.Imaging.PixelFormat]::Format32bppArgb)
for ($y = 0; $y -lt 40; $y++) { for ($x = 0; $x -lt 40; $x++) {
    if ($x + $y -lt 40) { $bitmap.SetPixel($x, $y, [Drawing.Color]::FromArgb(255, 0, 128, 0)) } } }
$bitmap.Save($picture); $bitmap.Dispose()

$glow = @{ GlowSize = '18 pt'; GlowColor = 'RGB(255,0,0)'; GlowColorTrans = '0%' }
$effects = [ordered]@{
    glow       = @{ group = $glow; member = @{ GlowSize = '9 pt'; GlowColor = 'RGB(0,0,255)'; GlowColorTrans = '0%' } }
    reflection = @{
        group  = @{ ReflectionSize = '60%'; ReflectionTrans = '30%'; ReflectionDist = '6 pt'; ReflectionBlur = '0 pt' }
        member = @{ ReflectionSize = '100%'; ReflectionTrans = '30%'; ReflectionDist = '2 pt'; ReflectionBlur = '0 pt' }
    }
    soft       = @{ group = @{ SoftEdgesSize = '12 pt' }; member = @{ SoftEdgesSize = '5 pt' } }
}
$shadow = @{ ShdwPattern = 1; ShdwForegnd = 'RGB(0,0,0)'; ShdwForegndTrans = '0%'; ShapeShdwType = 1
    ShapeShdwOffsetX = '0.4 in'; ShapeShdwOffsetY = '-0.3 in'; ShapeShdwBlur = '0 pt'; ShapeShdwShow = 1 }
$app = New-Object -ComObject Visio.InvisibleApp
$document = $null; $themed = $null
$cases = @()
function Set-Cells($shape, $cells) {
    foreach ($entry in $cells.GetEnumerator()) { $shape.CellsU($entry.Key).FormulaForceU = [string]$entry.Value }
}
$plain = [ordered]@{ FillPattern = 1; FillForegnd = 'RGB(255,192,0)'; LinePattern = 1; LineColor = 'RGB(0,0,0)'; LineWeight = '1 pt' }
try {
    $app.AlertResponse = 7
    $document = $app.Documents.Add('')
    function New-Box($x, $y, $w, $h, $cells = @{}) {
        $shape = $script:page.DrawRectangle($script:left + $x, $script:bottom + $y, $script:left + $x + $w, $script:bottom + $y + $h)
        Set-Cells $shape $plain; Set-Cells $shape $cells; $shape
    }
    function New-Group($shapes) {
        $selection = $script:page.CreateSelection(0)
        foreach ($shape in $shapes) { $selection.Select($shape, 2) }
        $selection.Group()
    }
    # An outline of the group itself, in inches of the group.
    function Add-Outline($group, [double]$x, [double]$y, [double]$w, [double]$h) {
        $group.AddSection(10) | Out-Null; $group.AddRow(10, 0, 137) | Out-Null
        $corners = @(@($x, $y), @(($x + $w), $y), @(($x + $w), ($y + $h)), @($x, ($y + $h)), @($x, $y))
        for ($i = 0; $i -lt 5; $i++) {
            $row = $group.AddRow(10, $i + 1, $(if ($i) { 139 } else { 138 }))
            $group.CellsSRC(10, $row, 0).FormulaU = $corners[$i][0].ToString($inch) + ' in'
            $group.CellsSRC(10, $row, 1).FormulaU = $corners[$i][1].ToString($inch) + ' in'
        }
        $group.CellsU('Geometry1.NoFill').FormulaU = '0'
        Set-Cells $group $plain; Set-Cells $group @{ FillForegnd = 'RGB(0,176,240)' }
    }
    function Apart($cells = @{}) { New-Box 0.7 1.6 0.5 0.8 $cells; New-Box 1.7 1.2 0.6 0.6 @{ FillForegnd = 'RGB(112,173,71)' } }
    # Puts a member on a layer that is off.
    function Hide-Member($group, [string]$name) {
        $layer = $script:page.Layers.Add($name); $layer.CellsC(4).FormulaU = '0'
        $group.Shapes.Item(2).CellsU('LayerMember').FormulaForceU = '"' + ($layer.Index - 1) + '"'
    }
    function New-Page([string]$name, $page, [int]$rows = 5) {
        $page.Name = $name; $script:page = $page; $script:count = 0
        $width = $script:columns * $script:cell + 0.2; $height = $rows * $script:cell + 0.2
        Set-Cells $page.PageSheet @{ PageWidth = "$width in"; PageHeight = "$height in" }
        Add-VisioFrame $page $width $height
    }
    function New-Case([string]$name, [scriptblock]$draw) {
        $index = $script:count++
        $script:left = 0.1 + $script:cell * ($index % $script:columns)
        $script:bottom = 0.1 + $script:cell * [math]::Floor($index / $script:columns)
        $shape = & $draw | Select-Object -Last 1
        $script:cases += [ordered]@{ page = $script:page.Name; name = $name; left = $script:left; bottom = $script:bottom }
        $shape
    }
    $gl = $effects.glow.group; $re = $effects.reflection.group; $rm = $effects.reflection.member
    $large = @{ 'Char.Size' = '24 pt' }
    $own = $shadow.Clone(); $own.ShapeShdwShow = 0
    $never = $shadow.Clone(); $never.ShapeShdwShow = 2
    $turn = @{ RotationXAngle = '40 deg'; RotationType = 1 }
    if ('effects' -in $Only) {
    foreach ($effect in $effects.Keys) {
        $on = $effects[$effect].group; $mine = $effects[$effect].member
        $page = if ($effect -eq 'glow') { $document.Pages.Item(1) } else { $document.Pages.Add() }
        New-Page $effect $page
        New-Case 'single' { $s = New-Box 0.9 1.4 1.2 0.8; Set-Cells $s $on; $s } | Out-Null
        New-Case 'single turned' { $s = New-Box 0.9 1.4 1.2 0.8; Set-Cells $s $on; Set-Cells $s @{ Angle = '30 deg' }; $s } | Out-Null
        New-Case 'apart' { $g = New-Group (Apart); Set-Cells $g $on; $g } | Out-Null
        New-Case 'overlapping' { $g = New-Group @((New-Box 0.8 1.4 0.9 0.8), (New-Box 1.3 1.1 0.8 0.7 @{ FillForegnd = 'RGB(112,173,71)' })); Set-Cells $g $on; $g } | Out-Null
        New-Case 'own geometry' { $g = New-Group (Apart); Add-Outline $g 0.1 -0.1 0.8 0.5; Set-Cells $g $on; $g } | Out-Null
        New-Case 'own geometry only behind' { $g = New-Group (Apart); Add-Outline $g 0.1 -0.1 0.8 0.5; Set-Cells $g $on; Set-Cells $g @{ DisplayMode = '1' }; $g } | Out-Null
        New-Case 'member effect, group effect' { $g = New-Group (Apart $mine); Set-Cells $g $on; $g } | Out-Null
        New-Case 'member effect only' { New-Group (Apart $mine) } | Out-Null
        New-Case 'nested, both' { $i = New-Group (Apart); Set-Cells $i $mine; $g = New-Group @($i, (New-Box 1.8 2.1 0.5 0.4)); Set-Cells $g $on; $g } | Out-Null
        New-Case 'nested, outer only' { $i = New-Group (Apart); $g = New-Group @($i, (New-Box 1.8 2.1 0.5 0.4)); Set-Cells $g $on; $g } | Out-Null
        New-Case 'turned' { $g = New-Group (Apart); Set-Cells $g $on; Set-Cells $g @{ Angle = '30 deg' }; $g } | Out-Null
        New-Case 'flipped down' { $g = New-Group (Apart); Set-Cells $g $on; Set-Cells $g @{ FlipY = '1' }; $g } | Out-Null
        New-Case 'flipped across, turned' { $g = New-Group (Apart); Set-Cells $g $on; Set-Cells $g @{ FlipX = '1'; Angle = '30 deg' }; $g } | Out-Null
        New-Case 'text, picture, arrow' {
            $text = New-Box 0.6 2.0 0.8 0.5 @{ FillPattern = 0; LinePattern = 0; 'Char.Size' = '24 pt' }; $text.Text = 'Ab'
            $image = $page.Import($picture)
            Set-Cells $image @{ PinX = "$($left + 2) in"; PinY = "$($bottom + 2.2) in"; Width = '0.7 in'; Height = '0.7 in' }
            $line = $page.DrawLine($left + 0.7, $bottom + 1.3, $left + 2.2, $bottom + 1.5)
            Set-Cells $line @{ LineWeight = '3 pt'; EndArrow = 4; EndArrowSize = 3 }
            $g = New-Group @($text, $image, $line); Set-Cells $g $on; $g
        } | Out-Null
        New-Case 'filled member with text' { $s = New-Box 0.9 1.4 1.2 0.8 @{ 'Char.Size' = '24 pt' }; $s.Text = 'Abcde fgh ij'; $g = New-Group @($s, (New-Box 0.6 2.3 0.3 0.3)); Set-Cells $g $on; $g } | Out-Null
        New-Case 'hidden member' { $g = New-Group (Apart); Hide-Member $g "off $effect"; Set-Cells $g $on; $g } | Out-Null
        New-Case 'member without outline' { $g = New-Group @((New-Box 0.7 1.6 0.5 0.8), (New-Box 1.7 1.2 0.6 0.6)); $g.Shapes.Item(2).CellsU('Geometry1.NoShow').FormulaForceU = '1'; Set-Cells $g $on; $g } | Out-Null
        New-Case 'see-through members' { $g = New-Group @((New-Box 0.8 1.4 0.9 0.8 @{ FillForegndTrans = '50%' }), (New-Box 1.3 1.1 0.8 0.7 @{ FillForegndTrans = '50%'; LinePattern = 0 })); Set-Cells $g $on; $g } | Out-Null
        New-Case 'member shadow' { $g = New-Group (Apart @{ ShdwPattern = 1; ShdwForegnd = 'RGB(0,0,0)'; ShdwForegndTrans = '0%'; ShapeShdwType = 1; ShapeShdwOffsetX = '0.3 in'; ShapeShdwOffsetY = '-0.2 in'; ShapeShdwBlur = '0 pt'; ShapeShdwShow = 0 }); Set-Cells $g $on; $g } | Out-Null
        New-Case 'group shadow' { $g = New-Group (Apart); Set-Cells $g $shadow; Set-Cells $g $on; $g } | Out-Null
        New-Case 'group text' { $g = New-Group (Apart); Set-Cells $g @{ 'Char.Size' = '24 pt' }; $g.Text = 'Abc'; Set-Cells $g $on; $g } | Out-Null
        New-Case 'from a master' {
            $g = New-Group (Apart); Set-Cells $g $on
            $master = $document.Masters.Drop($g, 0, 0); $x = $g.CellsU('PinX').ResultIU; $y = $g.CellsU('PinY').ResultIU
            $g.Delete(); $page.Drop($master, $x, $y)
        } | Out-Null
        New-Case 'from a style' {
            $style = $document.Styles.Add("$effect style", 'Normal', 0, 0, 1); Set-Cells $style $on
            $g = New-Group (Apart); $g.FillStyle = "$effect style"
            # The style reached the members too.
            foreach ($member in $g.Shapes) { $member.FillStyle = 'Normal'; Set-Cells $member $plain }
            Set-Cells $g.Shapes.Item(2) @{ FillForegnd = 'RGB(112,173,71)' }; $g
        } | Out-Null
        New-Case 'line member' { $line = $page.DrawLine($left + 0.7, $bottom + 1.3, $left + 2.2, $bottom + 1.3); $g = New-Group @($line, (New-Box 1.2 1.7 0.5 0.5)); Set-Cells $g $on; $g } | Out-Null
        New-Case 'member outside the box' { $g = New-Group (Apart); $g.Shapes.Item(2).CellsU('PinY').FormulaForceU = '-0.2 in'; Set-Cells $g $on; $g } | Out-Null
        Export-VisioPagePng $app $page (Join-Path $OutputDirectory "$effect.png") $PixelsPerInch
    }
    New-Page 'mixed' $document.Pages.Add()
    New-Case 'glow and reflection' { $g = New-Group (Apart); Set-Cells $g $re; Set-Cells $g $gl; $g } | Out-Null
    New-Case 'glow, reflection and shadow' { $g = New-Group (Apart); Set-Cells $g $re; Set-Cells $g $gl; Set-Cells $g $shadow; $g } | Out-Null
    New-Case 'one shape, all with text' { $s = New-Box 0.9 1.4 1.2 0.8 $large; $s.Text = 'Abc'; Set-Cells $s $re; Set-Cells $s $gl; Set-Cells $s @{ SoftEdgesSize = '8 pt' }; $s } | Out-Null
    New-Case 'one shape, glow and shadow' { $s = New-Box 0.9 1.4 1.2 0.8; Set-Cells $s $shadow; Set-Cells $s $gl; $s } | Out-Null
    New-Case 'glow and soft shadow' { $g = New-Group (Apart); Set-Cells $g $gl; Set-Cells $g $shadow; Set-Cells $g @{ ShapeShdwBlur = '6 pt' }; $g } | Out-Null
    New-Case 'text does not glow' { $s = New-Box 0.9 1.4 1.2 0.8 $large; Set-Cells $s @{ FillPattern = 0 }; $s.Text = 'Abc'; Set-Cells $s $gl; $s } | Out-Null
    New-Case 'text is reflected' { $s = New-Box 0.9 1.4 1.2 0.8 $large; $s.Text = 'Abc'; Set-Cells $s $re; $s } | Out-Null
    New-Case 'blurred reflection' { $g = New-Group (Apart); Set-Cells $g $re; Set-Cells $g @{ ReflectionBlur = '8 pt' }; $g } | Out-Null
    New-Case 'thick line' { $s = New-Box 0.9 1.4 1.2 0.8; Set-Cells $s @{ LineWeight = '14 pt' }; Set-Cells $s $re; $s } | Out-Null
    New-Case 'upside down' { $s = New-Box 0.9 1.4 1.2 0.8 $large; $s.Text = 'Abc'; Set-Cells $s $re; Set-Cells $s @{ Angle = '180 deg' }; $s } | Out-Null
    New-Case 'turned oval' { $s = $page.DrawOval($left + 0.8, $bottom + 1.4, $left + 2.2, $bottom + 2.2); Set-Cells $s $plain; Set-Cells $s $re; Set-Cells $s @{ Angle = '40 deg' }; $s } | Out-Null
    New-Case 'arrow down' { $s = $page.DrawLine($left + 0.9, $bottom + 2.2, $left + 2.1, $bottom + 1.6); Set-Cells $s $re; Set-Cells $s @{ LineWeight = '6 pt'; EndArrow = 4; EndArrowSize = 4 }; $s } | Out-Null
    New-Case 'turned group, reflected member' { $g = New-Group (Apart $rm); Set-Cells $g @{ Angle = '30 deg' }; $g } | Out-Null
    New-Case 'group glow, reflected member' { $g = New-Group (Apart $rm); Set-Cells $g $gl; $g } | Out-Null
    New-Case 'group shadow, reflected member' { $g = New-Group (Apart $rm); Set-Cells $g $shadow; $g } | Out-Null
    New-Case 'group glow, soft member' { $g = New-Group (Apart @{ SoftEdgesSize = '8 pt' }); Set-Cells $g $gl; $g } | Out-Null
    New-Case 'group text below' { $g = New-Group (Apart); Add-Outline $g 0.1 -0.1 0.8 0.5; Set-Cells $g $large; Set-Cells $g @{ TxtPinY = '-0.3 in' }; $g.Text = 'Abc'; Set-Cells $g $gl; $g } | Out-Null
    New-Case 'large glow' { $g = New-Group (Apart); Set-Cells $g $gl; Set-Cells $g @{ GlowSize = '40 pt' }; $g } | Out-Null
    New-Case 'see-through glow' { $g = New-Group (Apart); Set-Cells $g $gl; Set-Cells $g @{ GlowColorTrans = '60%' }; $g } | Out-Null
    New-Case 'picture glow' { $i = $page.Import($picture); Set-Cells $i @{ PinX = "$($left + 1.5) in"; PinY = "$($bottom + 2) in"; Width = '1 in'; Height = '1 in' }; Set-Cells $i $gl; $i } | Out-Null
    New-Case 'hidden member, no effect' { $g = New-Group (Apart); Hide-Member $g 'off none'; $g } | Out-Null
    New-Case 'hidden member, shadow' { $g = New-Group (Apart); Hide-Member $g 'off shadow'; Set-Cells $g $shadow; $g } | Out-Null
    New-Case 'group itself hidden, no effect' { $g = New-Group (Apart); Add-Outline $g 0.1 -0.1 0.8 0.5; Set-Cells $g @{ DisplayMode = '0' }; $g } | Out-Null
    New-Case 'group itself hidden, glow' { $g = New-Group (Apart); Add-Outline $g 0.1 -0.1 0.8 0.5; Set-Cells $g @{ DisplayMode = '0' }; Set-Cells $g $gl; $g } | Out-Null
    New-Case 'soft edges and shadow' { $s = New-Box 0.9 1.4 1.2 0.8; Set-Cells $s $shadow; Set-Cells $s @{ SoftEdgesSize = '10 pt' }; $s } | Out-Null
    Export-VisioPagePng $app $page (Join-Path $OutputDirectory 'mixed.png') $PixelsPerInch

    # What a group casts a shadow of once it has an effect, and what else effects repeat.
    New-Page 'more' $document.Pages.Add()
    New-Case 'own shadow' { $g = New-Group (Apart); Add-Outline $g 0.1 -0.1 0.8 0.5; Set-Cells $g $own; $g } | Out-Null
    New-Case 'own shadow, glow' { $g = New-Group (Apart); Add-Outline $g 0.1 -0.1 0.8 0.5; Set-Cells $g $own; Set-Cells $g $gl; $g } | Out-Null
    New-Case 'own shadow, reflection' { $g = New-Group (Apart); Add-Outline $g 0.1 -0.1 0.8 0.5; Set-Cells $g $own; Set-Cells $g $re; $g } | Out-Null
    New-Case 'own shadow, soft edges' { $g = New-Group (Apart); Add-Outline $g 0.1 -0.1 0.8 0.5; Set-Cells $g $own; Set-Cells $g $effects.soft.group; $g } | Out-Null
    New-Case 'own shadow, glow, no geometry' { $g = New-Group (Apart); Set-Cells $g $own; Set-Cells $g $gl; $g } | Out-Null
    New-Case 'own shadow, reflection, no geometry' { $g = New-Group (Apart); Set-Cells $g $own; Set-Cells $g $re; $g } | Out-Null
    New-Case 'own shadow, no geometry' { $g = New-Group (Apart); Set-Cells $g $own; $g } | Out-Null
    New-Case 'shadow 2, glow' { $g = New-Group (Apart); Set-Cells $g $never; Set-Cells $g $gl; $g } | Out-Null
    New-Case 'member shadow, own shadow, glow' { $g = New-Group (Apart $own); Set-Cells $g $own; Set-Cells $g $gl; $g } | Out-Null
    New-Case 'inner own shadow, glow' { $i = New-Group (Apart); Set-Cells $i $own; Set-Cells $i $gl; New-Group @($i, (New-Box 0.3 2.3 0.3 0.3)) } | Out-Null
    New-Case 'inner own shadow, outer glow' { $i = New-Group (Apart); Set-Cells $i $own; $g = New-Group @($i, (New-Box 0.3 2.3 0.3 0.3)); Set-Cells $g $gl; $g } | Out-Null
    New-Case 'soft shadow of a member, glow' { $g = New-Group (Apart $own); Set-Cells $g.Shapes.Item(1) @{ ShapeShdwBlur = '16 pt'; ShdwForegndTrans = '50%' }; Set-Cells $g $gl; $g } | Out-Null
    New-Case 'text of a turned group, glow' { $g = New-Group (Apart); Add-Outline $g 0.1 -0.1 0.8 0.5; Set-Cells $g $large; $g.Text = 'Abc'; Set-Cells $g $turn; Set-Cells $g $gl; $g } | Out-Null
    New-Case 'turned member, glow' { $s = New-Box 0.9 1.4 1.2 0.8 $large; $s.Text = 'Abc'; Set-Cells $s $turn; $g = New-Group @($s, (New-Box 0.3 2.3 0.3 0.3)); Set-Cells $g $gl; $g } | Out-Null
    New-Case 'bevel, reflection' { $s = New-Box 0.9 1.4 1.2 0.8; Set-Cells $s @{ BevelTopType = 1; BevelTopWidth = '12 pt'; BevelTopHeight = '12 pt' }; Set-Cells $s $re; $s } | Out-Null
    New-Case 'bevel in a group, reflection' { $s = New-Box 0.9 1.4 1.2 0.8; Set-Cells $s @{ BevelTopType = 1; BevelTopWidth = '12 pt'; BevelTopHeight = '12 pt'; Angle = '30 deg' }; $g = New-Group @($s, (New-Box 0.3 2.3 0.3 0.3)); Set-Cells $g $re; $g } | Out-Null
    New-Case 'bevel, both reflected' { $s = New-Box 0.9 1.7 1.2 0.6; Set-Cells $s @{ BevelTopType = 1; BevelTopWidth = '12 pt'; BevelTopHeight = '12 pt' }; Set-Cells $s $rm; $g = New-Group @($s, (New-Box 0.3 2.3 0.3 0.3)); Set-Cells $g $re; $g } | Out-Null
    New-Case 'dashed line, glow' { $l = $page.DrawLine($left + 0.7, $bottom + 1.8, $left + 2.3, $bottom + 1.8); Set-Cells $l @{ LinePattern = 2; LineWeight = '6 pt' }; $g = New-Group @($l, (New-Box 0.7 2.3 0.3 0.3)); Set-Cells $g $gl; $g } | Out-Null
    New-Case 'text box, reflection' { $s = New-Box 0.9 1.4 1.2 0.8 $large; $s.Text = 'Abc'; Set-Cells $s @{ FillPattern = 0; LinePattern = 0 }; Set-Cells $s $re; $s } | Out-Null
    New-Case 'picture, large glow' { $i = $page.Import($picture); Set-Cells $i @{ PinX = "$($left + 1.5) in"; PinY = "$($bottom + 1.6) in"; Width = '1 in'; Height = '1 in' }; Set-Cells $i $gl; Set-Cells $i @{ GlowSize = '40 pt' }; $i } | Out-Null
    New-Case 'picture, shadow' { $i = $page.Import($picture); Set-Cells $i @{ PinX = "$($left + 1.5) in"; PinY = "$($bottom + 1.6) in"; Width = '1 in'; Height = '1 in' }; Set-Cells $i $own; $i } | Out-Null
    New-Case 'thin lines, large glow' { $l = $page.DrawLine($left + 0.8, $bottom + 1.2, $left + 2.2, $bottom + 2.0); $k = $page.DrawLine($left + 0.8, $bottom + 2.0, $left + 1.4, $bottom + 2.0); $g = New-Group @($l, $k); Set-Cells $g $gl; Set-Cells $g @{ GlowSize = '30 pt' }; $g } | Out-Null
    New-Case 'text, large glow' { $s = New-Box 0.9 1.4 1.2 0.8 $large; $s.Text = 'Abc'; Set-Cells $s @{ FillPattern = 0; LinePattern = 0 }; $g = New-Group @($s, (New-Box 0.9 2.3 0.2 0.2)); Set-Cells $g $gl; Set-Cells $g @{ GlowSize = '30 pt' }; $g } | Out-Null
    New-Case 'reflected member, soft shadow, glow' { $g = New-Group (Apart $rm); Set-Cells $g $shadow; Set-Cells $g @{ ShapeShdwBlur = '6 pt' }; Set-Cells $g $gl; $g } | Out-Null
    New-Case 'extruded member, glow' { $s = New-Box 0.9 1.4 1.0 0.7; Set-Cells $s @{ BevelDepthSize = '30 pt'; RotationXAngle = '35 deg'; RotationYAngle = '-20 deg'; RotationType = 1 }; $g = New-Group @($s, (New-Box 0.3 2.3 0.3 0.3)); Set-Cells $g $gl; $g } | Out-Null
    Export-VisioPagePng $app $page (Join-Path $OutputDirectory 'more.png') $PixelsPerInch
    $document.SaveAs((Join-Path $OutputDirectory 'group-effects-native.vsdx')) | Out-Null
    }

    if ('theme' -in $Only) {
    $copy = Join-Path $OutputDirectory 'group-effects-theme-native.vsdx'
    Copy-Item $ThemeDrawing $copy
    $themed = $app.Documents.Open($copy)
    while ($themed.Pages.Count -gt 1) { $themed.Pages.Item(2).Delete(0) }
    $first = $themed.Pages.Item(1)
    while ($first.Shapes.Count) { $first.Shapes.Item(1).Delete() }
    New-Page 'theme' $first 1
    # The cells of the group follow the theme; those of its members are their own.
    $follow = @{}
    foreach ($name in 'GlowSize', 'GlowColor', 'GlowColorTrans', 'ReflectionSize', 'ReflectionTrans', 'ReflectionDist', 'ReflectionBlur', 'SoftEdgesSize') { $follow[$name] = 'THEMEVAL()' }
    $none = @{ GlowSize = '0 pt'; ReflectionSize = '0%'; SoftEdgesSize = '0 pt'; ShdwPattern = '0' }
    foreach ($matrix in 2, 4, 3) {
        New-Case "theme format $matrix" {
            $g = New-Group (Apart); foreach ($member in $g.Shapes) { Set-Cells $member $none }
            Set-Cells $g $follow; Set-Cells $g @{ QuickStyleEffectsMatrix = "$matrix" }; $g
        } | Out-Null
    }
    New-Case 'theme format 2, one shape' { $s = New-Box 0.9 1.4 1.2 0.8 $none; Set-Cells $s $follow; Set-Cells $s @{ QuickStyleEffectsMatrix = '2' }; $s } | Out-Null
    New-Case 'theme format 4, one shape' { $s = New-Box 0.9 1.4 1.2 0.8 $none; Set-Cells $s $follow; Set-Cells $s @{ QuickStyleEffectsMatrix = '4' }; $s } | Out-Null
    Export-VisioPagePng $app $page (Join-Path $OutputDirectory 'theme.png') $PixelsPerInch
    $themed.Save() | Out-Null
    }

    if ('edges' -in $Only) {
    # Drawn on a document of its own, so that the first two stay as they were recorded.
    if ('effects' -in $Only) { $document.Saved = $true; $document.Close(); $document = $app.Documents.Add('') }
    New-Page 'edges' $document.Pages.Item(1) 9
    $soft = @{ SoftEdgesSize = '10 pt' }
    $blurred = $shadow.Clone(); $blurred.ShapeShdwBlur = '6 pt'
    $off = @{ DisplayMode = '0' }
    function Whole($cells) { $g = New-Group (Apart $cells); Set-Cells $g $shadow; $g }
    function Hidden($cells) { $g = New-Group (Apart); Add-Outline $g 0.1 -0.1 0.8 0.5; Set-Cells $g $off; Set-Cells $g $cells; $g }
    function Turned($cells) { $g = New-Group (Apart); Set-Cells $g $gl; Set-Cells $g @{ RotationType = 1 }; Set-Cells $g $cells; $g }
    function Around($inner, $cells) { $g = New-Group @($inner, (New-Box 0.4 2.3 0.2 0.2)); Set-Cells $g $cells; $g }
    # The shadow of a reflection.
    New-Case 'one shape, reflection and shadow' { $s = New-Box 0.9 1.4 1.2 0.8; Set-Cells $s $re; Set-Cells $s $shadow; $s } | Out-Null
    New-Case 'soft group shadow, reflected member' { $g = Whole $rm; Set-Cells $g $blurred; $g } | Out-Null
    New-Case 'group shadow, blurred reflection' { Whole ($rm + @{}) | ForEach-Object { $_.Shapes.Item(1).CellsU('ReflectionBlur').FormulaU = '8 pt'; $_ } } | Out-Null
    New-Case 'group shadow, reflected group' { $i = New-Group (Apart); Set-Cells $i $re; Around $i $shadow } | Out-Null
    New-Case 'see-through group shadow, reflected member' { $g = Whole $rm; Set-Cells $g @{ ShdwForegndTrans = '50%' }; $g } | Out-Null
    New-Case 'group shadow, reflected member with a shadow' { $g = Whole ($rm + $own); $g } | Out-Null
    New-Case 'group shadow and reflection, reflected member' { $g = Whole $rm; Set-Cells $g $re; $g } | Out-Null
    # The shadow of soft edges.
    New-Case 'soft edges 5 pt, shadow' { $s = New-Box 0.9 1.4 1.2 0.8 $shadow; Set-Cells $s @{ SoftEdgesSize = '5 pt' }; $s } | Out-Null
    New-Case 'soft edges 20 pt, shadow' { $s = New-Box 0.9 1.4 1.2 0.8 $shadow; Set-Cells $s @{ SoftEdgesSize = '20 pt' }; $s } | Out-Null
    New-Case 'soft edges, soft shadow' { $s = New-Box 0.9 1.4 1.2 0.8 $blurred; Set-Cells $s $soft; $s } | Out-Null
    New-Case 'soft edges, see-through, shadow' { $s = New-Box 0.9 1.4 1.2 0.8 $shadow; Set-Cells $s $soft; Set-Cells $s @{ FillForegndTrans = '50%'; LinePattern = 0 }; $s } | Out-Null
    New-Case 'soft edges, glow, shadow' { $s = New-Box 0.9 1.4 1.2 0.8 $shadow; Set-Cells $s $soft; Set-Cells $s $gl; Set-Cells $s @{ GlowSize = '10 pt' }; $s } | Out-Null
    New-Case 'group shadow, soft member' { Whole $soft } | Out-Null
    New-Case 'soft line, shadow' { $l = $page.DrawLine($left + 0.7, $bottom + 1.5, $left + 2.0, $bottom + 2.2); Set-Cells $l $shadow; Set-Cells $l @{ LineWeight = '16 pt'; SoftEdgesSize = '5 pt' }; $l } | Out-Null
    New-Case 'soft edges with text, shadow' { $s = New-Box 0.9 1.4 1.2 0.8 $large; $s.Text = 'Abc'; Set-Cells $s $shadow; Set-Cells $s $soft; $s } | Out-Null
    New-Case 'soft edges, turned, shadow' { $s = New-Box 0.9 1.4 1.2 0.8 $shadow; Set-Cells $s $soft; Set-Cells $s @{ Angle = '30 deg' }; $s } | Out-Null
    # Groups that do not show themselves.
    New-Case 'group itself hidden, shadow of all' { Hidden $shadow } | Out-Null
    New-Case 'group itself hidden, own shadow' { Hidden $own } | Out-Null
    New-Case 'group itself hidden, own shadow, no geometry' { $g = New-Group (Apart); Set-Cells $g $off; Set-Cells $g $own; $g } | Out-Null
    New-Case 'group itself hidden, shadow 2' { Hidden $never } | Out-Null
    New-Case 'group itself hidden, reflection' { Hidden $re } | Out-Null
    New-Case 'group itself hidden, soft edges' { Hidden $soft } | Out-Null
    New-Case 'group itself hidden, glow, no geometry' { $g = New-Group (Apart); Set-Cells $g $off; Set-Cells $g $gl; $g } | Out-Null
    New-Case 'group itself hidden, glow, in a group' { Around (Hidden $gl) @{} } | Out-Null
    New-Case 'group itself hidden, glow around it' { Around (Hidden @{}) $gl } | Out-Null
    New-Case 'group itself hidden, clear glow' { Hidden ($gl + @{} | ForEach-Object { $c = $_.Clone(); $c.GlowColorTrans = '100%'; $c }) } | Out-Null
    New-Case 'group itself hidden, glow of a member' { $g = New-Group (Apart $effects.glow.member); Set-Cells $g $off; $g } | Out-Null
    # The glow of groups turned in 3-D.
    New-Case 'turned about x by 0, glow' { Turned @{ RotationXAngle = '0 deg' } } | Out-Null
    New-Case 'turned about x by 60, glow' { Turned @{ RotationXAngle = '60 deg' } } | Out-Null
    New-Case 'turned about y by 60, glow' { Turned @{ RotationYAngle = '60 deg' } } | Out-Null
    New-Case 'turned about both, glow' { Turned @{ RotationXAngle = '40 deg'; RotationYAngle = '40 deg' } } | Out-Null
    New-Case 'turned about z by 30, glow' { Turned @{ RotationZAngle = '30 deg' } } | Out-Null
    New-Case 'turned about x by 40, 9 pt glow' { Turned @{ RotationXAngle = '40 deg'; GlowSize = '9 pt' } } | Out-Null
    New-Case 'one shape turned about x by 60, glow' { $s = New-Box 0.9 1.4 1.2 0.8; Set-Cells $s $gl; Set-Cells $s @{ RotationType = 1; RotationXAngle = '60 deg' }; $s } | Out-Null
    # Glows around reflections and around each other.
    New-Case 'group glow, half reflection' { $g = New-Group (Apart $rm); $g.Shapes.Item(1).CellsU('ReflectionSize').FormulaU = '50%'; Set-Cells $g $gl; $g } | Out-Null
    New-Case 'group glow, blurred reflection' { $g = New-Group (Apart $rm); $g.Shapes.Item(1).CellsU('ReflectionBlur').FormulaU = '6 pt'; Set-Cells $g $gl; $g } | Out-Null
    New-Case 'group glow, turned reflected member' { $g = New-Group (Apart $rm); $g.Shapes.Item(1).CellsU('Angle').FormulaU = '30 deg'; Set-Cells $g $gl; $g } | Out-Null
    New-Case 'two glows' { $i = New-Group (Apart); Set-Cells $i @{ GlowSize = '9 pt'; GlowColor = 'RGB(0,0,255)'; GlowColorTrans = '0%' }; Around $i @{ GlowSize = '9 pt'; GlowColor = 'RGB(255,0,0)'; GlowColorTrans = '0%' } } | Out-Null
    New-Case 'three glows' { $i = New-Group (Apart); Set-Cells $i @{ GlowSize = '9 pt'; GlowColor = 'RGB(0,0,255)'; GlowColorTrans = '0%' }
        $m = New-Group @($i, (New-Box 2.1 2.3 0.2 0.2)); Set-Cells $m @{ GlowSize = '9 pt'; GlowColor = 'RGB(0,160,0)'; GlowColorTrans = '0%' }
        Around $m @{ GlowSize = '9 pt'; GlowColor = 'RGB(255,0,0)'; GlowColorTrans = '0%' } } | Out-Null
    New-Case 'text of a flipped group' { $g = New-Group (Apart); Set-Cells $g $large; $g.Text = 'Abc'; Set-Cells $g @{ FlipY = '1' }; $g } | Out-Null
    New-Case 'bevel' { New-Box 0.9 1.4 1.2 0.8 @{ BevelTopType = 1; BevelTopWidth = '12 pt'; BevelTopHeight = '12 pt' } } | Out-Null
    Export-VisioPagePng $app $page (Join-Path $OutputDirectory 'edges.png') $PixelsPerInch
    $document.SaveAs((Join-Path $OutputDirectory 'group-effects-edges-native.vsdx')) | Out-Null
    }
    [ordered]@{ application = 'Microsoft Visio'; version = $app.Version; build = $app.Build; cases = $cases } |
        ConvertTo-Json -Depth 5 | Set-Content (Join-Path $OutputDirectory 'evidence.json') -Encoding utf8
} finally {
    if ($themed) { $themed.Saved = $true; $themed.Close() }
    if ($document) { $document.Saved = $true; $document.Close() }
    $app.Quit()
}
Write-Output $OutputDirectory
