param([Parameter(Mandatory=$true)][string]$OutputDirectory)
# Capture the group-local connector cells after each transform, then read them back in
# Visio. Pass a fresh directory. Only page1.xml is used as a test input, with the existing
# group-glued-connector.vsdx package, so the fixture does not duplicate the stencil.
$ErrorActionPreference = 'Stop'
$directory = (New-Item -ItemType Directory -Path $OutputDirectory).FullName
$app = New-Object -ComObject Visio.InvisibleApp
$app.AlertResponse = 7
try {
    $doc = $app.Documents.Add('')
    try {
        $page = $doc.Pages.Item(1)
        $a = $page.DrawRectangle(1,2,3,3)
        $b = $page.DrawRectangle(5,4,7,5)
        $a.AutoConnect($b,0)
        $selection = $page.CreateSelection(0,256)
        foreach ($shape in @($a,$b,$page.Shapes.Item(3))) { $selection.Select($shape,2) }
        $group = $selection.Group()
        $doc.SaveAs((Join-Path $directory 'source.vsdx')) | Out-Null
        $group.CellsU('PinY').ResultIU = 6.5
        $doc.SaveAs((Join-Path $directory 'moved.vsdx')) | Out-Null
        $group.CellsU('Angle').ResultIU = 0.5
        $doc.SaveAs((Join-Path $directory 'turned.vsdx')) | Out-Null
        $group.CellsU('Width').ResultIU = 7
        $group.CellsU('Height').ResultIU = 4
        $doc.SaveAs((Join-Path $directory 'sized.vsdx')) | Out-Null
    } finally {
        $doc.Saved = $true
        $doc.Close()
    }
    $zip = [IO.Compression.ZipFile]::OpenRead((Join-Path $directory 'source.vsdx'))
    try {
        [IO.Compression.ZipFileExtensions]::ExtractToFile($zip.GetEntry('visio/pages/page1.xml'),(Join-Path $directory 'group-internal-connector.xml'))
    } finally { $zip.Dispose() }
    $evidence = [ordered]@{ application='Microsoft Visio'; version=$app.Version }
    foreach ($step in @('source','moved','turned','sized')) {
        $doc = $app.Documents.OpenEx((Join-Path $directory "$step.vsdx"),66)
        try {
            $page = $doc.Pages.Item(1)
            if ($page.Connects.Count -ne 2) { throw "Missing connections at $step" }
            $connector = $page.Shapes.Item(1).Shapes.Item(3)
            $evidence[$step] = foreach ($cell in @('BeginX','BeginY','EndX','EndY','Geometry1.X2','Geometry1.Y2','TxtPinX','TxtPinY')) {
                $connector.CellsU($cell).ResultIU
            }
        } finally { $doc.Close() }
    }
    $evidence | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $directory 'group-internal-connector.json') -Encoding utf8
} finally { $app.Quit() }
