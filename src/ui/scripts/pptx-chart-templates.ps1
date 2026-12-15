# Run with pwsh on Windows after bun run build. Checks the native chart object model
# and reloads PowerPoint's own saved files. Never edits an existing presentation.
param([string]$OutputDirectory = (Join-Path ([IO.Path]::GetTempPath()) ("pptx-charts-" + [guid]::NewGuid())))
$ErrorActionPreference = 'Stop'
$folder = (New-Item -Path $OutputDirectory -ItemType Directory).FullName
$builder = Join-Path $PSScriptRoot 'pptx-chart-templates.ts'
& bun $builder $folder
if ($LASTEXITCODE) { throw "Generating templates failed in $folder" }

# XlChartType as reported by desktop PowerPoint 16. A combination reports xlCombination.
$types = @{
    'column-clustered' = 51; 'column-stacked' = 52; 'column-percentStacked' = 53
    'bar-clustered' = 57; 'bar-stacked' = 58; 'bar-percentStacked' = 59
    'line-clustered' = 65; 'line-stacked' = 66; 'line-percentStacked' = 67
    'area-clustered' = 1; 'area-stacked' = 76; 'area-percentStacked' = 77
    pie = 5; doughnut = -4120; scatter = 74
    histogram = 118; pareto = 122; funnel = 123; treemap = 117; sunburst = 120
    boxWhisker = 121; regionMap = 140; waterfall = 119
    ofPie = 68; barOfPie = 71; bubble = 15; radar = 81; stock = 88
    bar3D = 60; column3D = 54; line3D = -4101; pie3D = -4102; area3D = -4098
    surface = 84; combo = -4111
}
$existing = Get-Process -Name POWERPNT -ErrorAction SilentlyContinue
$app = New-Object -ComObject PowerPoint.Application
try {
    foreach ($name in (Get-Content (Join-Path $folder 'templates.json') -Raw | ConvertFrom-Json)) {
        $deck = $app.Presentations.Open((Join-Path $folder "$name.pptx"), -1, 0, 0)
        try {
            $seen = @{}
            foreach ($slide in $deck.Slides) {
                $shapes = @($slide.Shapes | Where-Object { $_.HasChart -eq -1 })
                if ($shapes.Count -ne 1) { throw "$name slide $($slide.SlideIndex) lost its chart" }
                $chart = $shapes[0].Chart
                $title = [string]$chart.ChartTitle.Text
                if ($seen.ContainsKey($title) -or $types[$title] -ne $chart.ChartType) {
                    throw "$name $title has unexpected type $($chart.ChartType) or duplicate title"
                }
                if ($title -eq 'combo' -and ($chart.SeriesCollection(1).ChartType -ne 51 -or $chart.SeriesCollection(2).ChartType -ne 65)) {
                    throw "$name lost a combination plot"
                }
                $seen[$title] = $true
            }
            if ($seen.Count -ne $types.Count) { throw "$name has $($seen.Count) distinct charts" }
            $deck.SaveCopyAs((Join-Path $folder "$name.office.pptx"), 24)
            Write-Output "PowerPoint $($app.Version) checked $name with $($seen.Count) charts"
        } finally { $deck.Close() }
    }
} finally {
    if (-not $existing -and $app.Presentations.Count -eq 0) { $app.Quit() }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
& bun $builder $folder --verify
if ($LASTEXITCODE) { throw "Checking native files failed in $folder" }
Write-Output "Files in $folder"
