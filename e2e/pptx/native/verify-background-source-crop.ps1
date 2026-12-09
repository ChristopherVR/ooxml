param([Parameter(Mandatory)][string]$InputPath, [Parameter(Mandatory)][string]$OutputDirectory, [switch]$Destination)
$ErrorActionPreference = 'Stop'
if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { throw 'A different PowerPoint process is in use.' }
$source = (Get-Item -LiteralPath $InputPath).FullName
$output = (Get-Item -LiteralPath $OutputDirectory).FullName
$resaved = Join-Path $output 'native-resaved.pptx'
$app = $null
$deck = $null
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression.FileSystem
if ($Destination) {
    $samples = @(@(0.12, 0.18), @(0.42, 0.18), @(0.77, 0.18), @(0.42, 0.65), @(0.77, 0.65), @(0.77, 0.93))
    $insetTag = 'fillRect'
    $insetEdges = 'l','t','r','b'
    $expectedInsets = '20000,-25000,10000,15000'
    $expected = '255,255,255','80,80,180','200,80,180','80,200,180','200,200,180','255,255,255'
} else {
    $samples = @(@(0.12, 0.18), @(0.77, 0.18), @(0.12, 0.65), @(0.77, 0.65))
    $insetTag = 'srcRect'
    $insetEdges = 'l','t','b'
    $expectedInsets = '25000,25000,25000'
    $expected = '80,80,180','200,80,180','80,140,180','200,140,180'
}
function Sample-Slide($slide, [string]$target) {
    $slide.Export($target, 'PNG', 1280, 720)
    $image = [Drawing.Bitmap]::new($target)
    try {
        foreach ($point in $samples) {
            $color = $image.GetPixel([Math]::Floor($point[0] * $image.Width), [Math]::Floor($point[1] * $image.Height))
            "$($color.R),$($color.G),$($color.B)"
        }
    } finally {
        $image.Dispose()
    }
}
function Read-Insets([string]$path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $reader = [IO.StreamReader]::new($zip.GetEntry('ppt/slides/slide1.xml').Open())
        try { [xml]$xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $node = $xml.SelectSingleNode("//*[local-name()='bgPr']//*[local-name()='$insetTag']")
        if (!$node) { throw 'No slide background insets' }
        @($insetEdges | ForEach-Object { $node.GetAttribute($_) }) -join ','
    } finally {
        $zip.Dispose()
    }
}
try {
    $app = New-Object -ComObject PowerPoint.Application
    $deck = $app.Presentations.Open($source, $true, $false, $false)
    $opened = @(Sample-Slide $deck.Slides.Item(1) (Join-Path $output 'native-open.png'))
    $deck.SaveCopyAs($resaved)
    $deck.Close()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($deck)
    $deck = $null
    $deck = $app.Presentations.Open($resaved, $true, $false, $false)
    $roundTrip = @(Sample-Slide $deck.Slides.Item(1) (Join-Path $output 'native-reopened.png'))
    $sourceInsets = Read-Insets $source
    $savedInsets = Read-Insets $resaved
    $result = [pscustomobject]@{Version=$app.Version; Build=$app.Build; SourceInsets=$sourceInsets; SavedInsets=$savedInsets; Opened=$opened; Reopened=$roundTrip}
    $result | ConvertTo-Json
    if ($sourceInsets -ne $expectedInsets -or $savedInsets -ne $sourceInsets -or ($opened -join ';') -ne ($expected -join ';') -or ($roundTrip -join ';') -ne ($expected -join ';')) {
        throw 'Unexpected background insets or native pixels'
    }
} finally {
    if ($deck) { $deck.Close(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($deck) }
    if ($app) { $app.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
