# Shared by the recorders that compare the cells of a page before and after an edit: the cells of the
# page parts of a saved drawing, what differs between two of them, and a format set as a command does.
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Read-Parts([string]$path) {
    # Every cell of every page part: page part name, then `shape|section|row|cell` with V, U and F.
    $pages = [ordered]@{}
    # Visio keeps the saved file open.
    $file = [IO.File]::Open($path, 'Open', 'Read', 'ReadWrite, Delete')
    $zip = [IO.Compression.ZipArchive]::new($file, 'Read')
    try {
        foreach ($entry in $zip.Entries | Where-Object { $_.FullName -match '^visio/pages/page\d+\.xml$' }) {
            $xml = [xml]::new(); $stream = $entry.Open(); try { $xml.Load($stream) } finally { $stream.Dispose() }
            $cells = [ordered]@{}
            foreach ($node in $xml.GetElementsByTagName('Cell')) {
                $keys = @($node.GetAttribute('N')); $owner = $node.ParentNode
                while ($owner.LocalName -ne 'Shape') {
                    if ($owner.LocalName -eq 'PageSheet' -or -not $owner.ParentNode) { break }
                    $index = $owner.GetAttribute('IX'); $label = $owner.GetAttribute('N')
                    $keys = @($(if ($owner.LocalName -eq 'Section') { if ($index) { "$label`:$index" } else { $label } } elseif ($label) { $label } else { $index })) + $keys
                    $owner = $owner.ParentNode
                }
                if ($owner.LocalName -ne 'Shape') { continue }
                $value = [ordered]@{ V = $node.GetAttribute('V') }
                foreach ($name in 'U', 'F', 'E') { if ($node.HasAttribute($name)) { $value[$name] = $node.GetAttribute($name) } }
                $cells["$($owner.GetAttribute('ID'))|$($keys -join '|')"] = $value
            }
            $pages[($entry.Name -replace '\D', '')] = $cells
        }
    } finally { $zip.Dispose(); $file.Dispose() }
    $pages
}
function Compare-Cells($before, $after) {
    $changed = [ordered]@{}
    foreach ($key in $after.Keys) {
        if (($before[$key] | ConvertTo-Json -Compress) -cne ($after[$key] | ConvertTo-Json -Compress)) { $changed[$key] = $after[$key] }
    }
    foreach ($key in $before.Keys) { if (-not $after.Contains($key)) { $changed[$key] = $null } }
    $changed
}
# Without visSetBlastGuards (2) a guarded cell keeps its formula, as it does for a command.
function Set-Format($shape, [string]$name, [string]$formula) {
    $cell = $shape.CellsU($name)
    [int16[]]$stream = $cell.Section, $cell.Row, $cell.Column
    try { [void]$shape.SetFormulas($stream, [object[]]@($formula), 0) } catch { }
    if ($shape.Type -eq 2) { foreach ($part in $shape.Shapes) { Set-Format $part $name $formula } }
}
