# What Visio's own Check Diagram finds: one drawing with connectors, lines, a group, layers,
# categories, Shape Data, a container with members on and inside its edge, a callout and a list;
# one rule per line of visio-validation-expressions.txt (0| shape, 1| page, 2| document), checked by Visio itself
# (Document.Validation.Validate) and saved with the issues it raised. A filter rule has the test
# FALSE, so it raises an issue exactly where its filter holds; a test rule has no filter, so it
# raises one where its test does not hold. Outputs, read by src/core/visio/validation-check.test.ts and edit-validation.test.ts:
#   validation-rules-native.vsdx    the drawing, its rules and the issues Visio raised
#   validation-cff-native.vsdx      the same for a cross-functional flowchart Visio built
#   validation-ignore-*.vsdx, .txt  what re-checking keeps (IDs, ignored issues and rules)
#   validation-import-*.vsdx        RuleSets.AddCopy into a drawing that has rule sets already
# Own invisible Visio instance; no open document is attached to or changed.
param([string]$OutputDirectory = (Join-Path $env:TEMP ('visio-validation-rules-' + [guid]::NewGuid())))
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $OutputDirectory | Out-Null
$expressions = Get-Content (Join-Path $PSScriptRoot 'visio-validation-expressions.txt') | Where-Object { $_ }
# Every enabled rule set when $ruleSet is $null: PowerShell can only pass that as a wrapped Nothing.
function Invoke-Check($validation, $ruleSet) {
    $set = if ($ruleSet) { $ruleSet } else { [Runtime.InteropServices.DispatchWrapper]::new($null) }
    $validation.GetType().InvokeMember('Validate', 'InvokeMethod', $null, $validation, @($set, 1)) | Out-Null
}
$chartExpressions = @('ROLE()=0', 'ROLE()=1', 'ROLE()=2', 'ROLE()=4', 'HASCATEGORY("Swimlane")', '1|AGGCOUNT(FILTERSET(SHAPESONPAGE(),"HASCATEGORY(""Swimlane"")"))>0') +
    @(foreach ($name in 'CONTAINERMEMBERS', 'LISTMEMBERS', 'PARENTCONTAINERS', 'CALLOUTS', 'ONBOUNDARYOF') { 0..8 | ForEach-Object { "AGGCOUNT($name())=$_" } }) +
    @('AGGCOUNT(FILTERSET(PARENTCONTAINERS(),"HASCATEGORY(""Swimlane"")"))=0', 'AGGCOUNT(FILTERSET(PARENTCONTAINERS(),"ROLE()=2"))>1',
        'STRSAME(LEFT(MASTERNAME(750),8),"Swimlane")', 'STRSAME(LEFT(MASTERNAME(750),9),"Start/End")', 'NOT(STRSAME(SHAPETEXT(TheText), ""))', 'STRSAME(LEFT(NAME(0),6),"Sheet.")', 'STRSAME(LEFT(NAME(0),9),"Swimlane.")', 'STRSAME(MASTERNAME(750),"CFF Container:CFF Container")', 'STRSAME(MASTERNAME(750),"CFF Container:Sheet.6")', 'STRSAME(LEFT(MASTERNAME(750),13),"CFF Container")',
        'STRSAME(MASTERNAME(750),"CFF Container:Sheet.5")', 'STRSAME(MASTERNAME(750),"Swimlane:Sheet.5")', 'STRSAME(MASTERNAME(750),"Swimlane:Sheet.6")', 'STRSAME(MASTERNAME(750),"Swimlane:Sheet.7")')
$app = New-Object -ComObject Visio.InvisibleApp
$app.AlertResponse = 7
function Set-Name($shape, $name) { $shape.Name = $name; $shape }
function Add-Point($shape, $x, $y, $type) {
    $shape.AddSection(7) | Out-Null; $shape.AddRow(7, 0, 153) | Out-Null
    $shape.CellsSRC(7, 0, 0).FormulaU = $x; $shape.CellsSRC(7, 0, 1).FormulaU = $y
    $shape.CellsSRC(7, 0, 4).FormulaU = $type
}
function Add-Row($shape, $section, $name, $formula) {
    $shape.AddNamedRow($section, $name, 0) | Out-Null
    $shape.CellsU($(if ($section -eq 242) { "User.$name" } else { "Prop.$name" })).FormulaU = $formula
}
try {
    $document = $app.Documents.Add('')
    $page = $document.Pages.Item(1)
    $a = Set-Name ($page.DrawRectangle(1, 1, 2, 2)) 'A'; $a.Text = 'Alpha'
    $b = Set-Name ($page.DrawRectangle(4, 1, 5, 2)) 'B'
    $c = Set-Name ($page.DrawRectangle(7, 1, 8, 2)) 'C'; $c.Text = ' '
    function Add-Connector($name, $from, $to) {
        $connector = Set-Name ($page.Drop($app.ConnectorToolDataObject, 3, 9)) $name
        if ($from) { $connector.CellsU('BeginX').GlueTo($from.CellsU('PinX')) }
        if ($to) { $connector.CellsU('EndX').GlueTo($to.CellsU('PinX')) }
        $connector
    }
    Add-Connector 'ConnAB' $a $b | Out-Null
    Add-Connector 'ConnAB2' $a $b | Out-Null
    Add-Connector 'ConnLoop' $b $b | Out-Null
    Add-Connector 'ConnBhalf' $b $null | Out-Null
    Add-Connector 'ConnEndC' $null $c | Out-Null
    Add-Connector 'ConnFree' $null $null | Out-Null
    Set-Name ($page.DrawLine(1, 3, 2, 3)) 'LineFree' | Out-Null
    $routable = Set-Name ($page.DrawLine(1, 9, 2, 9)) 'LineRoutable'; $routable.CellsU('ObjType').FormulaU = '2'
    $placeable = Set-Name ($page.DrawRectangle(3, 9, 4, 10)) 'BoxRoutable'; $placeable.CellsU('ObjType').FormulaU = '2'
    $line = Set-Name ($page.DrawLine(5, 3, 6, 3)) 'LineBC'
    Add-Point $b 'Width*1' 'Height*1' '0'; Add-Point $c 'Width*1' 'Height*1' '0'
    $line.CellsU('BeginX').GlueTo($b.CellsSRC(7, 0, 0)); $line.CellsU('EndX').GlueTo($c.CellsSRC(7, 0, 0))
    $two = Set-Name ($page.DrawRectangle(9, 3, 10, 4)) 'Two'
    Add-Point $two 'Width*0' 'Height*0' '1'; $two.CellsSRC(7, 0, 0).GlueTo($c.CellsSRC(7, 0, 0))
    # A group with a connector glued to a shape inside it.
    $selection = $page.CreateSelection(0)
    $selection.Select($page.DrawRectangle(1, 5, 2, 6), 2); $selection.Select($page.DrawRectangle(2.5, 5, 3.5, 6), 2)
    $group = Set-Name ($selection.Group()) 'Group'
    $inner = Set-Name ($group.Shapes.Item(1)) 'In1'; Set-Name ($group.Shapes.Item(2)) 'In2' | Out-Null
    Add-Connector 'ConnIn1C' $inner $c | Out-Null
    # Groups in a group: how deep a check looks.
    function Join-Shapes($first, $second, $name) {
        $selection = $page.CreateSelection(0); $selection.Select($first, 2); $selection.Select($second, 2)
        Set-Name ($selection.Group()) $name
    }
    $deep = Join-Shapes (Set-Name ($page.DrawRectangle(1, 11, 1.5, 11.5)) 'DeepA') (Set-Name ($page.DrawRectangle(2, 11, 2.5, 11.5)) 'DeepB') 'Deep3'
    $deep = Join-Shapes $deep (Set-Name ($page.DrawRectangle(3, 11, 3.5, 11.5)) 'DeepC') 'Deep2'
    Join-Shapes $deep (Set-Name ($page.DrawRectangle(4, 11, 4.5, 11.5)) 'DeepD') 'Deep1' | Out-Null
    # A group whose members cannot be selected.
    Join-Shapes (Set-Name ($page.DrawRectangle(6, 13, 6.5, 13.5)) 'ShutA') (Set-Name ($page.DrawRectangle(7, 13, 7.5, 13.5)) 'ShutB') 'Shut' | Out-Null
    $page.Shapes.ItemU('Shut').CellsU('SelectMode').FormulaU = '0'
    # A guide and a picture.
    Set-Name ($page.AddGuide(1, 0, 14)) 'Guide' | Out-Null
    $picture = Join-Path $OutputDirectory 'dot.png'
    [IO.File]::WriteAllBytes($picture, [Convert]::FromBase64String('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='))
    Set-Name ($page.Import($picture)) 'Picture' | Out-Null
    Remove-Item $picture
    # A connector glued to a point on a line, and one glued to another connector's point.
    $rail = Set-Name ($page.DrawLine(1, 12, 4, 12)) 'Rail'; Add-Point $rail 'Width*0.5' 'Height*0' '0'
    $tap = Add-Connector 'ConnTap' $null $a; $tap.CellsU('BeginX').GlueTo($rail.CellsSRC(7, 0, 0))
    # Text of two paragraphs, and text that is a field.
    (Set-Name ($page.DrawRectangle(6, 11, 7, 12)) 'Lines').Text = "One`nTwo"
    $field = Set-Name ($page.DrawRectangle(8, 11, 9, 12)) 'Field'; $field.Text = 'Page '
    $characters = $field.Characters; $characters.Begin = 5; $characters.End = 5; $characters.AddCustomFieldU('PAGENUMBER()', 0)
    $layer = $page.Layers.Add('Flowchart'); $layer.Add($a, 1); $layer.Add($b, 1)
    $page.Layers.Add('Empty layer') | Out-Null
    foreach ($shape in @($a, $inner)) { Add-Row $shape 242 'msvShapeCategories' '"Flowchart;Start/End"' }
    Add-Row $a 243 'Num' '"12"'; Add-Row $b 243 'Num' '""'; Add-Row $c 243 'Num' '12'
    Add-Row $two 243 'Num' '1/0'; Add-Row $a 243 'Other' '"x1"'
    # A container with two members inside it, one on its edge and one member that left it.
    $stencil = $app.Documents.OpenEx($app.GetBuiltInStencilFile(2, 0), 64)
    $selection = $page.CreateSelection(0)
    $selection.Select((Set-Name ($page.DrawRectangle(5, 5, 5.5, 5.5)) 'Member1'), 2)
    $selection.Select((Set-Name ($page.DrawRectangle(6, 5, 6.5, 5.5)) 'Member2'), 2)
    $container = Set-Name ($page.DropContainer($stencil.Masters.Item(1), $selection)) 'Container'
    $container.ContainerProperties.ResizeAsNeeded = 0
    $edge = Set-Name ($page.DrawRectangle(5.5, 5.5, 5.7, 5.7)) 'Edge'
    $container.ContainerProperties.AddMember($edge, 2)
    $edge.CellsU('PinX').ResultIU = $container.CellsU('PinX').ResultIU + $container.CellsU('Width').ResultIU / 2
    $edge.CellsU('PinY').ResultIU = $container.CellsU('PinY').ResultIU
    Add-Content (Join-Path $OutputDirectory 'notes.txt') "Edge: boundary members $(@($container.ContainerProperties.GetMemberShapes(0)).Count), relation $($edge.SpatialRelation($container, 0, 0))"
    $callouts = $app.Documents.OpenEx($app.GetBuiltInStencilFile(3, 0), 64)
    Set-Name ($page.DropCallout($callouts.Masters.Item(1), $c)) 'Callout' | Out-Null
    $list = Set-Name ($page.DrawRectangle(1, 7, 4, 8)) 'List'
    Add-Row $list 242 'msvStructureType' '"List"'; Add-Row $list 242 'msvSDListDirection' '0'
    $list.ContainerProperties.InsertListMember((Set-Name ($page.DrawRectangle(5, 7, 5.5, 7.5)) 'L1'), 1)
    $list.ContainerProperties.InsertListMember((Set-Name ($page.DrawRectangle(6, 7, 6.5, 7.5)) 'L2'), 2)
    # A background between two foreground pages; the second page is metric.
    $back = $document.Pages.Add(); $back.Background = 1; $back.Name = 'Back'; $back.DrawRectangle(1, 1, 2, 2) | Out-Null
    $second = $document.Pages.Add(); $second.Name = 'Second'
    $second.PageSheet.CellsU('PageScale').FormulaU = '1 mm'; $second.PageSheet.CellsU('DrawingScale').FormulaU = '1 mm'
    $metric = $second.DrawRectangle(1, 1, 2, 2); $metric.CellsU('Width').FormulaU = '25.4 mm'
    $metric.CellsU('Angle').FormulaU = '90 deg'
    $document.Pages.Item(1).Name = 'First'

    $validation = $document.Validation
    $sets = @{}
    foreach ($kind in 'Filters', 'Tests') { $sets[$kind] = $validation.RuleSets.Add($kind) }
    $index = 0
    foreach ($entry in $expressions) {
        $target = 0; $expression = $entry
        if ($entry -match '^([012])\|(.*)$') { $target = [int]$Matches[1]; $expression = $Matches[2] }
        foreach ($kind in 'Filters', 'Tests') {
            # A test is the opposite of its filter; a sample shows it.
            if ($kind -eq 'Tests' -and $index % 10) { continue }
            $rule = $sets[$kind].Rules.Add("$kind$index"); $rule.TargetType = $target
            $rule.Description = $entry
            if ($kind -eq 'Filters') { $rule.FilterExpression = $expression; $rule.TestExpression = 'FALSE' }
            else { $rule.TestExpression = $expression }
        }
        $index++
    }
    Invoke-Check $validation $null
    $named = $page.Shapes.ItemU('ConnAB'); Add-Row $named 242 'm' 'MASTERNAME(750)'; Add-Row $named 242 'n' 'MASTERNAME(0)'
    Add-Content (Join-Path $OutputDirectory 'notes.txt') "MASTERNAME(750) '$($named.CellsU('User.m').ResultStrU(''))', MASTERNAME(0) '$($named.CellsU('User.n').ResultStrU(''))', Master.NameU '$($named.Master.NameU)'"
    $named.CellsU('User.m').FormulaU = '0'; $named.CellsU('User.n').FormulaU = '0'
    $document.SaveAs((Join-Path $OutputDirectory 'validation-rules-native.vsdx')) | Out-Null
    foreach ($kind in 'Filters', 'Tests') { $sets[$kind].Delete() }

    # What a second check keeps. Each step is saved as validation-ignore-<step>.vsdx.
    $one = $validation.RuleSets.Add('One'); $other = $validation.RuleSets.Add('Two')
    $text = $one.Rules.Add('NoText'); $text.Description = 'Shape has no text'; $text.Category = 'Text'
    $text.FilterExpression = 'STRSAME(LEFT(NAME(0),1),"C",1)'; $text.TestExpression = 'LEN(SHAPETEXT(TheText))>0'
    $pageRule = $one.Rules.Add('Page'); $pageRule.TargetType = 1; $pageRule.TestExpression = 'FALSE'
    $documentRule = $other.Rules.Add('Document'); $documentRule.TargetType = 2; $documentRule.TestExpression = 'FALSE'
    $step = 0
    function Save-Step($label) {
        $script:step++
        $issues = for ($i = 1; $i -le $validation.Issues.Count; $i++) {
            $issue = $validation.Issues.Item($i)
            "$($issue.ID):$($issue.Rule.NameU)$(if ($issue.Ignored) { ':ignored' })"
        }
        Add-Content (Join-Path $OutputDirectory 'notes.txt') "$($script:step) $label => $($issues -join ' ')"
        $document.SaveAs((Join-Path $OutputDirectory "validation-ignore-$($script:step).vsdx")) | Out-Null
    }
    Invoke-Check $validation $null; Save-Step 'checked'
    $validation.Issues.Item(1).Ignored = $true; $validation.Issues.Item(3).Ignored = $true
    $validation.Issues.Item($validation.Issues.Count).Ignored = $true; Save-Step 'three issues ignored'
    Invoke-Check $validation $null; Save-Step 'checked again'
    $b.Text = 'Beta'; $c.Text = ''; Invoke-Check $validation $null; Save-Step 'C lost its text'
    $pageRule.Ignored = $true; Save-Step 'page rule ignored'
    Invoke-Check $validation $null; Save-Step 'checked with the rule ignored'
    $pageRule.Ignored = $false; Save-Step 'page rule not ignored'
    Invoke-Check $validation $null; Save-Step 'checked again'
    $other.Enabled = $false; Invoke-Check $validation $null; Save-Step 'second set disabled and checked'
    Invoke-Check $validation $one; Save-Step 'first set alone'
    $c.Delete(); Invoke-Check $validation $null; Save-Step 'C deleted'

    $target = $app.Documents.Add('')
    $existing = $target.Validation.RuleSets.Add('One'); $existing.Description = 'own'; $existing.Rules.Add('Old') | Out-Null
    $existing.Rules.Item(1).TestExpression = 'FALSE'
    $kept = $target.Validation.RuleSets.Add('Keep'); $kept.Rules.Add('Kept') | Out-Null; $kept.Rules.Item(1).TestExpression = 'FALSE'
    $target.Pages.Item(1).DrawRectangle(1, 1, 2, 2) | Out-Null
    Invoke-Check $target.Validation $null
    $target.SaveAs((Join-Path $OutputDirectory 'validation-import-before.vsdx')) | Out-Null
    $one.Description = 'imported'; $pageRule.Ignored = $true
    $copy = $target.Validation.RuleSets
    $copy.GetType().InvokeMember('AddCopy', 'InvokeMethod', $null, $copy, @($one)) | Out-Null
    $copy.GetType().InvokeMember('AddCopy', 'InvokeMethod', $null, $copy, @($other)) | Out-Null
    $target.SaveAs((Join-Path $OutputDirectory 'validation-import-after.vsdx')) | Out-Null
    $copy.GetType().InvokeMember('AddCopy', 'InvokeMethod', $null, $copy, @($other, 'ONE')) | Out-Null
    Add-Content (Join-Path $OutputDirectory 'notes.txt') "a copy named ONE: $((1..$copy.Count | ForEach-Object { $copy.Item($_).NameU }) -join ', ')"

    # A flowchart Visio built: lanes, phases and their lists, with Microsoft's published rules.
    $source = Join-Path $OutputDirectory 'cff-source.vsdx'
    Copy-Item (Join-Path $PSScriptRoot '../../../src/core/visio/__fixtures__/cross-functional-native-phase.vsdx') $source
    $chart = $app.Documents.OpenEx($source, 64)
    for ($i = $chart.Validation.RuleSets.Count; $i -ge 1; $i--) { $chart.Validation.RuleSets.Item($i).Delete() }
    $set = $chart.Validation.RuleSets.Add('Chart'); $index = 0
    foreach ($entry in $chartExpressions) {
        $rule = $set.Rules.Add("Chart$index"); $index++; $rule.Description = $entry
        if ($entry -match '^1\|(.*)$') { $rule.TargetType = 1; $rule.FilterExpression = $Matches[1] } else { $rule.FilterExpression = $entry }
        $rule.TestExpression = 'FALSE'
    }
    Invoke-Check $chart.Validation $null
    $chart.SaveAs((Join-Path $OutputDirectory 'validation-cff-native.vsdx')) | Out-Null
} finally {
    foreach ($open in @($app.Documents)) { $open.Saved = $true }
    $app.Quit()
}
Write-Output $OutputDirectory
