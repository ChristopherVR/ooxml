/**
 * chart-ext-editor-actions.ts: editor-facing actions for the three
 * previously passthrough-only chart15 extension families (limitations.md
 * "Office chart extensions" row):
 *
 * - {@link hideChartSeries} / {@link restoreFilteredSeries}: PowerPoint's
 *   "Chart Filters" series toggle (`c15:filteredBarSeries` et al, modelled
 *   as {@link PptxChartData.filteredSeries} in core). Restoring a series
 *   whose own cached name/categories were empty (the auto-generated-title
 *   case) falls back to `c15:filteredSeriesTitle`/`filteredCategoryTitle`
 *   (`chartData.filteredSeriesTitle`/`filteredCategoryTitle`), which exist
 *   for exactly this scenario.
 * - {@link setDataLabelsRangeCache}: edits one cached label string of a
 *   series' `c15:datalabelsRange` ("Value From Cells"), keeping the range
 *   formula itself untouched (core re-derives `c15:dlblRangeCache` on save,
 *   see `chart-data-labels-range.ts`).
 *
 * Every function is a pure decision function returning a new `PptxChartData`
 * (or `null` when the edit does not apply), so each binding's chart editor
 * only has to map user intent onto these calls.
 *
 * @module render/chart-ext-editor-actions
 */
import { chartDataEditRefusal } from 'ooxml-core/pptx';
import type { PptxChartData, PptxChartFilteredSeries, PptxChartSeries } from 'ooxml-core/pptx';

import { movedChartSeries, pickedChartSeries } from './chart-format/chart-series-selection';
import type { ChartQuickFilterSeriesDescriptor } from './chart-quick-actions';

/**
 * Hide a currently-visible series (PowerPoint's Chart Filters "uncheck a
 * series"): moves it out of {@link PptxChartData.series} into
 * {@link PptxChartData.filteredSeries}, keeping its data and identity. The
 * chart must keep at least one visible series.
 *
 * Keep the series' c:idx and its independent c:order. In a deck saved by
 * PowerPoint, a hidden series can have the last index and still appear in
 * the middle of the Chart Filters list.
 */
export function hideChartSeries(data: PptxChartData, seriesIndex: number): PptxChartData | null {
	if (chartDataEditRefusal(data)) return null;
	if (data.series.length <= 1 || seriesIndex < 0 || seriesIndex >= data.series.length) {
		return null;
	}
	const series = data.series[seriesIndex]!;
	let idx = series.idx;
	if (idx === undefined) {
		const taken = new Set([
			...data.series.flatMap((item, i) => (i === seriesIndex ? [] : [item.idx ?? i])),
			...(data.filteredSeries ?? []).map((f) => f.idx),
		]);
		idx = 0;
		while (taken.has(idx)) {
			idx++;
		}
	}
	const filteredEntry: PptxChartFilteredSeries = {
		idx,
		order: series.order ?? idx,
		name: series.name,
		categories: data.categories,
		values: series.values,
		...(series.uniqueId ? { uniqueId: series.uniqueId } : {}),
		// Full snapshot so restoreFilteredSeries can bring back everything
		// (fill/line formatting, marker, data labels, ...), not just name and
		// values: this used to silently reset a series with a picture fill
		// or any other non-default formatting to plain defaults on restore.
		originalSeries: series,
	};
	return {
		...data,
		series: data.series.filter((_, i) => i !== seriesIndex),
		filteredSeries: [...(data.filteredSeries ?? []), filteredEntry],
	};
}

/**
 * Restore a series PowerPoint's Chart Filters hid (the reverse of
 * {@link hideChartSeries}): moves it from {@link PptxChartData.filteredSeries}
 * back into {@link PptxChartData.series} at its stored plot position (not always appended
 * last, which used to leave a restored series permanently reordered to the
 * end of the chart, its legend, and its plot/stacking order). When the
 * filtered entry itself carries no cached name (PowerPoint auto-generated
 * one, e.g. "Series 3"), falls back to {@link PptxChartData.filteredSeriesTitle};
 * when it carries no cached categories, falls back to
 * {@link PptxChartData.filteredCategoryTitle} or the chart's current
 * categories.
 */
export function restoreFilteredSeries(
	data: PptxChartData,
	filteredIndex: number,
): PptxChartData | null {
	const filtered = data.filteredSeries?.[filteredIndex];
	if (!filtered || chartDataEditRefusal(data)) {
		return null;
	}
	const name = filtered.name ?? data.filteredSeriesTitle ?? `Series ${data.series.length + 1}`;
	const categories = data.categories;
	const values =
		filtered.values ??
		(filtered.categories ?? data.filteredCategoryTitle)?.map(() => 0) ??
		categories.map(() => 0);
	// A series hidden by hideChartSeries this session carries a full
	// originalSeries snapshot: use it as-is (fill/line formatting, marker,
	// data labels, everything) rather than the bare name/values reconstruction
	// below, which used to reset a series with a picture fill or any other
	// non-default formatting to plain defaults on restore. A filtered series
	// that came from parsing the file (already hidden when opened) has no
	// snapshot to draw on, since the parser only reads name/cat/val/uniqueId
	// off the real c15:ser node; that case keeps the bare reconstruction.
	const restored: PptxChartSeries = filtered.originalSeries
		? { ...filtered.originalSeries, idx: filtered.idx }
		: {
				name,
				values,
				idx: filtered.idx,
				...(filtered.order !== filtered.idx ? { order: filtered.order } : {}),
				...(filtered.uniqueId ? { uniqueId: filtered.uniqueId } : {}),
				...(filtered.seriesChartType ? { seriesChartType: filtered.seriesChartType } : {}),
				...(filtered.axisId !== undefined ? { axisId: filtered.axisId } : {}),
			};
	const insertAt = data.series.findIndex((s, i) => (s.order ?? s.idx ?? i) > filtered.order);
	const nextSeries = [...data.series];
	nextSeries.splice(insertAt === -1 ? nextSeries.length : insertAt, 0, restored);
	const remainingFiltered = (data.filteredSeries ?? []).filter((_, i) => i !== filteredIndex);
	return {
		...data,
		series: nextSeries,
		...(remainingFiltered.length > 0
			? { filteredSeries: remainingFiltered }
			: { filteredSeries: undefined }),
	};
}

/**
 * Edit one cached label string of a series' `c15:datalabelsRange` ("Value
 * From Cells"). `pointIndex` is padded with empty strings if it falls beyond
 * the current cache length. The range formula (`dataLabelsRange.formula`)
 * is left untouched: only the cache PowerPoint shows without the source
 * workbook changes. Returns the ORIGINAL series unchanged (not `null`) when
 * it has no `dataLabelsRange` to edit, so a caller can always assign the
 * result.
 */
export function setDataLabelsRangeCache(
	series: PptxChartSeries,
	pointIndex: number,
	text: string,
): PptxChartSeries {
	const range = series.dataLabelOptions?.dataLabelsRange;
	if (!range || pointIndex < 0) {
		return series;
	}
	const cache = [...range.cache];
	while (cache.length <= pointIndex) {
		cache.push('');
	}
	cache[pointIndex] = text;
	return {
		...series,
		dataLabelOptions: { ...series.dataLabelOptions, dataLabelsRange: { ...range, cache } },
	};
}

/**
 * `data` with `edit` applied to the series a panel shows at `position` of `shown`, wherever the
 * model has it now (see `movedChartSeries`), or `null` when that series is gone.
 */
export function editShownChartSeries(
	data: PptxChartData,
	shown: readonly PptxChartSeries[],
	position: number,
	edit: (series: PptxChartSeries) => PptxChartSeries,
): PptxChartData | null {
	const at = movedChartSeries(shown, position, data.series);
	if (at === undefined) return null;
	return { ...data, series: data.series.map((series, i) => (i === at ? edit(series) : series)) };
}

/** {@link hideChartSeries} for the series a panel shows at `position` of `shown`. */
export function hideShownChartSeries(
	data: PptxChartData,
	shown: readonly PptxChartSeries[],
	position: number,
): PptxChartData | null {
	const at = movedChartSeries(shown, position, data.series);
	return at === undefined ? null : hideChartSeries(data, at);
}

/** Checks or unchecks one row of the Chart Filters list; `null` when nothing changes. */
export function toggleChartFilter(
	data: PptxChartData,
	row: ChartQuickFilterSeriesDescriptor,
): PptxChartData | null {
	if (row.filteredIndex !== undefined) return restoreFilteredSeries(data, row.filteredIndex);
	const picked = { position: row.seriesIndex ?? -1, idx: row.seriesIdx, count: row.seriesCount };
	const at = pickedChartSeries(data, picked);
	return at === undefined ? null : hideChartSeries(data, at);
}
