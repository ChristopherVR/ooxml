param([Parameter(Mandatory = $true)][string]$OutputDirectory)
# Records how native Visio 16 lays out a list and what it lets in: directions, alignments, resize modes,
# headings, turned members and lists, category rules and Lock Container. list-layout.json holds numbers
# and names only, asserted in src/core/visio/edit-list-layout.test.ts. COM only: an invisible application of
# its own; nothing here moves a pointer, so what a drag does is not recorded.
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $OutputDirectory | Out-Null
$out = (Resolve-Path $OutputDirectory).Path
$app = New-Object -ComObject Visio.InvisibleApp
$app.AlertResponse = 7
function Round6($value) { [Math]::Round($value, 6) + 0 }
function Set-User($shape, [string]$name, [string]$formula) {
	if (-not $shape.SectionExists(242, 0)) { [void]$shape.AddSection(242) }
	[void]$shape.AddNamedRow(242, $name, 0)
	$shape.CellsU("User.$name").FormulaU = $formula
}
function Get-Frame($shape) { , @((Round6 $shape.CellsU('PinX').ResultIU), (Round6 $shape.CellsU('PinY').ResultIU), (Round6 $shape.CellsU('Width').ResultIU), (Round6 $shape.CellsU('Height').ResultIU)) }
function New-List($page, $case) {
	$list = $page.DrawRectangle(5, 5, 11, 8)
	Set-User $list 'msvStructureType' '"List"'
	Set-User $list 'msvSDListDirection' "$([int]$case.direction)"
	Set-User $list 'msvSDListAlignment' "$([int]$case.alignment)"
	Set-User $list 'msvSDListSpacing' '0.25'
	Set-User $list 'msvSDContainerMargin' '0.125'
	Set-User $list 'msvSDContainerResize' "$([int]$case.resize)"
	if ($case.heading) { Set-User $list 'msvSDContainerHeadingHeight' "$($case.heading)"; Set-User $list 'visHeadingHeight' "$($case.heading)" }
	if ($case.listAngle) { $list.CellsU('Angle').FormulaU = "$($case.listAngle) deg" }
	if ($case.flip) { $list.CellsU('FlipX').FormulaU = 'TRUE' }
	$list
}
$cases = @()
foreach ($direction in 0..3) { foreach ($alignment in 0..2) { $cases += @{ direction = $direction; alignment = $alignment; resize = $alignment } } }
foreach ($resize in 0..2) { $cases += @{ direction = 0; alignment = 0; resize = $resize }; $cases += @{ direction = 2; alignment = 1; resize = $resize; heading = 0.3 } }
foreach ($angle in 30, 90, 200) { foreach ($direction in 0..3) { $cases += @{ direction = $direction; alignment = $direction % 3; resize = 1; memberAngle = $angle } } }
foreach ($direction in 0..3) { $cases += @{ direction = $direction; alignment = $direction % 3; resize = 1; listAngle = 180 }; $cases += @{ direction = $direction; alignment = $direction % 3; resize = 1; flip = $true } }
try {
	$results = @()
	$number = 0
	foreach ($case in $cases) {
		if ($number++ % 12 -eq 0) { foreach ($d in @($app.Documents)) { $d.Saved = $true; $d.Close() }; $doc = $app.Documents.Add('') }
		$page = $doc.Pages.Add()
		$list = New-List $page $case
		$sizes = @(1, 0.75), @(1.2, 1), @(0.8, 1.25)
		$items = @(); $steps = @()
		$state = { param($step)
			[ordered]@{ step = $step; list = Get-Frame $list; order = @($list.ContainerProperties.GetListMembers() | ForEach-Object { $id = $_; for ($i = 0; $i -lt $items.Count; $i++) { if ($items[$i].ID -eq $id) { $i } } }); items = @($items | ForEach-Object { , (Get-Frame $_) }) }
		}
		foreach ($size in $sizes) {
			$item = $page.DrawRectangle(1, 1, 1 + $size[0], 1 + $size[1])
			if ($case.memberAngle -and $items.Count -eq 1) { $item.CellsU('Angle').FormulaU = "$($case.memberAngle) deg" }
			$items += $item
			$list.ContainerProperties.InsertListMember($item, $items.Count)
			$steps += & $state "insert"
		}
		$list.ContainerProperties.ReorderListMember($items[0], 3)
		$steps += & $state 'first to third'
		$results += [ordered]@{ direction = $case.direction; alignment = $case.alignment; resize = $case.resize; heading = [double]$case.heading; listAngle = [double]$case.listAngle; flip = [bool]$case.flip; memberAngle = [double]$case.memberAngle; steps = $steps }
	}
	# What a list lets in as an item, what it takes as a member of its container instead, and what a lock stops.
	$doc = $app.Documents.Add('')
	$rules = @(
		@{}, @{ msvSDListRequiredCategories = 'Red' }, @{ msvSDListRequiredCategories = 'red' }, @{ msvSDListRequiredCategories = 'Blue' }
		@{ msvSDListExcludedCategories = 'Red' }, @{ msvSDListExcludedCategories = 'red' }
		@{ msvSDListRequiredCategories = 'Blue'; msvSDContainerRequiredCategories = 'Blue' }, @{ msvSDListRequiredCategories = 'Blue'; msvSDContainerRequiredCategories = 'Red' }, @{ msvSDListRequiredCategories = 'Blue'; msvSDContainerRequiredCategories = 'red' }
		@{ msvSDListRequiredCategories = 'Blue'; msvSDContainerExcludedCategories = 'Red' }, @{ msvSDListRequiredCategories = 'Blue'; msvSDContainerExcludedCategories = 'red' }
	)
	$membership = @()
	foreach ($rule in $rules) {
		$page = $doc.Pages.Add()
		$list = New-List $page @{ direction = 0; alignment = 1; resize = 0 }
		foreach ($name in $rule.Keys) { Set-User $list $name "`"$($rule[$name])`"" }
		$item = $page.DrawRectangle(6, 6, 7, 7); Set-User $item 'msvShapeCategories' '"Red"'
		$asItem = $true; try { $list.ContainerProperties.InsertListMember($item, 1) } catch { $asItem = $false }
		$asMember = $null; if (-not $asItem) { $asMember = $true; try { $list.ContainerProperties.AddMember($item, 1) } catch { $asMember = $false } }
		$membership += [ordered]@{ rules = $rule; categories = 'Red'; item = $asItem; member = $asMember; list = $list.CellsU('Relationships').FormulaU; shape = $item.CellsU('Relationships').FormulaU; frame = Get-Frame $list; place = Get-Frame $item }
	}
	$locks = @()
	foreach ($noReorder in $null, '0', '1') {
		$page = $doc.Pages.Add()
		$list = New-List $page @{ direction = 0; alignment = 1; resize = 0 }
		if ($noReorder) { Set-User $list 'msvSDListNoReorder' $noReorder }
		$pair = @(1, 2) | ForEach-Object { $item = $page.DrawRectangle(1, 1, 2, 2); $list.ContainerProperties.InsertListMember($item, $_); $item }
		$list.ContainerProperties.LockMembership = $true
		$reordered = $true; try { $list.ContainerProperties.ReorderListMember($pair[0], 2) } catch { $reordered = $false }
		$locks += [ordered]@{ noReorder = $noReorder; reordered = $reordered; order = @($list.ContainerProperties.GetListMembers() | ForEach-Object { if ($_ -eq $pair[0].ID) { 0 } else { 1 } }) }
	}
	[ordered]@{ version = $app.Version + '.' + $app.Build; cases = $results; membership = $membership; locks = $locks } | ConvertTo-Json -Depth 12 -Compress | Set-Content -Encoding utf8NoBOM (Join-Path $out 'list-layout.json')
	"Recorded $($results.Count) layouts, $($membership.Count) rules and $($locks.Count) locks in $out."
} finally {
	foreach ($d in @($app.Documents)) { $d.Saved = $true }
	$app.Quit()
}
