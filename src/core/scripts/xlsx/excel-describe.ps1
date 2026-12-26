# What Excel understood of an open workbook, through its documented object model (dot-sourced by
# xlsx-excel-acceptance.ps1): connections, slicers, timelines, sheet views, conditional formats,
# filters, tables and PivotTables. A member that throws is reported as its message.
function Read-Member([scriptblock]$Get) {
	try { $value = & $Get; if ($null -eq $value) { '' } else { $value } } catch { "! $($_.Exception.InnerException.Message ?? $_.Exception.Message)" }
}

function Get-RangeText($range) {
	$lines = @()
	for ($r = 1; $r -le $range.Rows.Count; $r++) {
		$line = for ($c = 1; $c -le $range.Columns.Count; $c++) { [string]$range.Cells.Item($r, $c).Text }
		$lines += ($line -join ' | ')
	}
	return , $lines
}

function Get-FilterDescription($filter) {
	$columns = @()
	for ($i = 1; $i -le $filter.Filters.Count; $i++) {
		$one = $filter.Filters.Item($i)
		if (-not $one.On) { continue }
		$criteria = Read-Member { $one.Criteria1 }
		if ($criteria -is [__ComObject]) { $criteria = "icon $(Read-Member { $criteria.Index }) of set $(Read-Member { $criteria.Parent.ID })" }
		$columns += "$i operator=$(Read-Member { $one.Operator }) $($criteria -join ',')"
	}
	$sort = @()
	for ($i = 1; $i -le $filter.Sort.SortFields.Count; $i++) {
		$field = $filter.Sort.SortFields.Item($i)
		$sort += "$($field.Key.Address($false, $false)) on=$($field.SortOn) order=$($field.Order)"
	}
	return [ordered]@{ range = $filter.Range.Address($false, $false); columns = $columns; sort = $sort }
}

function Get-RuleDescription($rule) {
	$text = "priority=$($rule.Priority) type=$($rule.Type) $($rule.AppliesTo.Address($false, $false)) stop=$(Read-Member { $rule.StopIfTrue }) pivot=$(Read-Member { $rule.PTCondition })"
	if ($rule.Type -eq 6) {
		$icons = for ($i = 1; $i -le $rule.IconCriteria.Count; $i++) {
			$one = $rule.IconCriteria.Item($i)
			"$(Read-Member { $one.Icon })@$(Read-Member { $one.Type }):$(Read-Member { $one.Value })"
		}
		$text += " set=$(Read-Member { $rule.IconSet.ID }) reverse=$($rule.ReverseOrder) iconOnly=$($rule.ShowIconOnly) icons=$($icons -join ',')"
	} elseif ($rule.Type -eq 1 -or $rule.Type -eq 2) { $text += " $(Read-Member { $rule.Formula1 })" }
	return $text
}

function Get-PivotDescription($pivot) {
	$filters = for ($i = 1; $i -le $pivot.ActiveFilters.Count; $i++) {
		$one = $pivot.ActiveFilters.Item($i)
		"$(Read-Member { $one.PivotField.Name }) type=$($one.FilterType) $(Read-Member { $one.Value1 }) $(Read-Member { $one.Value2 })"
	}
	$items = for ($i = 1; $i -le $pivot.PivotFields().Count; $i++) {
		$field = $pivot.PivotFields($i)
		$count = Read-Member { $field.CalculatedItems().Count }
		if ($count -is [int]) { for ($k = 1; $k -le $count; $k++) { $one = $field.CalculatedItems().Item($k); "$($field.Name)[$($one.Name)] $(Read-Member { $one.Formula })" } }
	}
	$before = Get-RangeText $pivot.TableRange2
	$address = $pivot.TableRange2.Address($false, $false)
	$refreshed = Read-Member { $pivot.RefreshTable() }
	return [ordered]@{
		name         = $pivot.Name
		range        = $address
		cache        = $pivot.CacheIndex
		filters      = @($filters)
		items        = @($items)
		formulas     = @(for ($i = 1; $i -le $pivot.CalculatedFields().Count; $i++) { "$($pivot.CalculatedFields().Item($i).Name) $($pivot.CalculatedFields().Item($i).Formula)" })
		errorText    = "$($pivot.DisplayErrorString) $($pivot.ErrorString)"
		emptyText    = "$($pivot.DisplayNullString) $($pivot.NullString)"
		cells        = $before
		refreshed    = $refreshed
		rangeAfter   = $pivot.TableRange2.Address($false, $false)
		cellsAfter   = Get-RangeText $pivot.TableRange2
	}
}

function Get-SlicerDescription($cache) {
	$out = [ordered]@{
		name    = $cache.Name
		source  = Read-Member { $cache.SourceName }
		type    = Read-Member { $cache.SlicerCacheType }
		slicers = @(for ($i = 1; $i -le $cache.Slicers.Count; $i++) { $one = $cache.Slicers.Item($i); "$($one.Name) '$($one.Caption)' on $($one.Parent.Name) style=$(Read-Member { $one.Style.Name ?? $one.Style }) columns=$(Read-Member { $one.NumberOfColumns }) at $([math]::Round($one.Left)),$([math]::Round($one.Top)) $([math]::Round($one.Width))x$([math]::Round($one.Height))" })
	}
	$out.pivots = @(Read-Member { for ($i = 1; $i -le $cache.PivotTables.Count; $i++) { "$($cache.PivotTables.Item($i).Parent.Name)!$($cache.PivotTables.Item($i).Name)" } })
	if ($out.type -eq 2) {
		$state = $cache.TimelineState
		$out.selection = "$(Read-Member { $state.SingleRangeFilterState }) $(Read-Member { $state.StartDate }) $(Read-Member { $state.EndDate })"
	} else {
		$out.items = @(Read-Member { for ($i = 1; $i -le $cache.SlicerItems.Count; $i++) { $one = $cache.SlicerItems.Item($i); "$($one.Caption)=$($one.Selected)" } })
	}
	return $out
}

function Get-HiddenRows($range) {
	@(foreach ($row in $range.Rows) { if ($row.Hidden) { $row.Row } }) -join ','
}

function Get-SheetDescription($ws) {
	$out = [ordered]@{ name = $ws.Name }
	$out.views = @(Read-Member { for ($i = 0; $i -lt $ws.NamedSheetViews.Count; $i++) { $ws.NamedSheetViews.GetItemAt($i).Name } })
	$rules = $ws.Cells.FormatConditions
	$out.rules = @(for ($i = 1; $i -le $rules.Count; $i++) { Read-Member { Get-RuleDescription $rules.Item($i) } })
	if ($ws.AutoFilterMode) { $out.filter = Get-FilterDescription $ws.AutoFilter }
	$out.hiddenRows = Get-HiddenRows $ws.UsedRange
	$out.tables = @(for ($i = 1; $i -le $ws.ListObjects.Count; $i++) {
			$table = $ws.ListObjects.Item($i)
			$entry = [ordered]@{ name = $table.Name; range = $table.Range.Address($false, $false); source = $table.SourceType }
			if ($table.ShowAutoFilter) { $entry.filter = Get-FilterDescription $table.AutoFilter }
			if ($table.SourceType -eq 3) {
				$query = $table.QueryTable
				$entry.query = "$(Read-Member { $query.Name }) connection=$(Read-Member { $query.WorkbookConnection.Name }) refreshOnOpen=$(Read-Member { $query.RefreshOnFileOpen })"
			}
			$entry
		})
	$out.queries = @(for ($i = 1; $i -le $ws.QueryTables.Count; $i++) { $ws.QueryTables.Item($i).Name })
	$out.pivots = @(for ($i = 1; $i -le $ws.PivotTables().Count; $i++) { Get-PivotDescription $ws.PivotTables($i) })
	return $out
}

function Get-WorkbookDescription($wb) {
	return [ordered]@{
		connections = @(for ($i = 1; $i -le $wb.Connections.Count; $i++) { $one = $wb.Connections.Item($i); "$($one.Name) type=$($one.Type) '$($one.Description)' $(if ($one.Type -eq 1) { Read-Member { $one.OLEDBConnection.Connection } }) $(if ($one.Type -eq 1) { Read-Member { $one.OLEDBConnection.CommandText } })" })
		slicers     = @(for ($i = 1; $i -le $wb.SlicerCaches.Count; $i++) { Get-SlicerDescription $wb.SlicerCaches.Item($i) })
		sheets      = @(for ($i = 1; $i -le $wb.Worksheets.Count; $i++) { Get-SheetDescription $wb.Worksheets.Item($i) })
	}
}
