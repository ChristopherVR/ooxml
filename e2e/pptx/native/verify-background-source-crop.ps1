param([Parameter(Mandatory)][string]$InputPath, [Parameter(Mandatory)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { throw 'A different PowerPoint process is in use.' }
$source = (Get-Item -LiteralPath $InputPath).FullName
$output = (Get-Item -LiteralPath $OutputDirectory).FullName
$resaved = Join-Path $output 'native-resaved.pptx'
$app = $null
$deck = $null
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression.FileSystem
$samples = @(@(0.12, 0.18), @(0.77, 0.18), @(0.12, 0.65), @(0.77, 0.65))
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
function Read-Crop([string]$path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $reader = [IO.StreamReader]::new($zip.GetEntry('ppt/slides/slide1.xml').Open())
        try { [xml]$xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $node = $xml.SelectSingleNode("//*[local-name()='bgPr']//*[local-name()='srcRect']")
        if (!$node) { throw 'No slide background crop' }
        @($node.GetAttribute('l'), $node.GetAttribute('t'), $node.GetAttribute('b')) -join ','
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
    $expected = '80,80,180','200,80,180','80,140,180','200,140,180'
    $sourceCrop = Read-Crop $source
    $nativeCrop = Read-Crop $resaved
    $result = [pscustomobject]@{Version=$app.Version; Build=$app.Build; SourceCrop=$sourceCrop; SavedCrop=$nativeCrop; Opened=$opened; Reopened=$roundTrip}
    $result | ConvertTo-Json
    if ($sourceCrop -ne '25000,25000,25000' -or $nativeCrop -ne $sourceCrop -or ($opened -join ';') -ne ($expected -join ';') -or ($roundTrip -join ';') -ne ($expected -join ';')) {
        throw 'Unexpected background crop or native pixels'
    }
} finally {
    if ($deck) { $deck.Close(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($deck) }
    if ($app) { $app.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
