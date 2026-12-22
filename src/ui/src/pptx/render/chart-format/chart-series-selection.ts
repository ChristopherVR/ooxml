/**
 * The selected chart element, remembered by the series' own index (`c:idx`).
 *
 * A Format pane target (`series:1`) and a picked mark name their series by
 * position, and undo, redo and a save that joins chart groups change
 * positions. A pick therefore also keeps the series' index, and every reader
 * asks here for the position the series has now. A series that is gone, or
 * whose index another series shares, is not found: the selection falls back
 * to the chart area (or to no mark), never to another series.
 *
 * @module render/chart-format/chart-series-selection
 */
import type { PptxChartFormatTargetKey } from 'ooxml-core/pptx';
import { chartFormatTargetKey, parseChartFormatTargetKey } from 'ooxml-core/pptx';

import type { ChartPartRef } from '../chart-view-model-types';

/** The part of a chart model a selection reads. */
export interface ChartSeriesIndexes {
	readonly series: readonly { readonly idx?: number | undefined }[];
}

/** The chart a selection is made on: any element, of which only a chart has data. */
export interface ChartSelectionOwner {
	id: string;
	chartData?: ChartSeriesIndexes | undefined;
}

/** The current element of one chart (Chart Format > Current Selection). */
export interface ChartFormatSelection {
	elementId: string;
	/** The element's key when it was picked. */
	target: PptxChartFormatTargetKey;
	/** `c:idx` of the series the key names; absent for other elements and for a series without one. */
	seriesIdx?: number;
}

/** The position now of the series picked at `position` with index `idx`, or `undefined`. */
function currentPosition(
	data: ChartSeriesIndexes,
	position: number,
	idx: number | undefined,
): number | undefined {
	// A series added in this session has no index until the chart is saved.
	if (idx === undefined) {
		const series = data.series[position];
		return series && series.idx === undefined ? position : undefined;
	}
	const at = data.series.findIndex((series) => series.idx === idx);
	return at < 0 || data.series.some((series, i) => i > at && series.idx === idx) ? undefined : at;
}

/** Picks `target` of `chart`; an empty key picks the chart area. */
export function pickChartFormatTarget(
	chart: ChartSelectionOwner,
	target: PptxChartFormatTargetKey,
): ChartFormatSelection {
	const parsed = parseChartFormatTargetKey(target);
	const position = parsed && 'seriesIndex' in parsed ? parsed.seriesIndex : undefined;
	const idx = position === undefined ? undefined : chart.chartData?.series[position]?.idx;
	return {
		elementId: chart.id,
		target: target || 'chartArea',
		...(idx === undefined ? {} : { seriesIdx: idx }),
	};
}

/** The key now of the element `selection` picked on `chart`; the chart area for any other chart. */
export function currentChartFormatTarget(
	selection: ChartFormatSelection | null | undefined,
	chart: ChartSelectionOwner | null | undefined,
): PptxChartFormatTargetKey {
	if (!selection || !chart || selection.elementId !== chart.id) return 'chartArea';
	const parsed = parseChartFormatTargetKey(selection.target);
	if (!chart.chartData || !parsed || !('seriesIndex' in parsed)) return selection.target;
	if (parsed.seriesIndex === undefined) return selection.target;
	const at = currentPosition(chart.chartData, parsed.seriesIndex, selection.seriesIdx);
	return at === undefined ? 'chartArea' : chartFormatTargetKey({ ...parsed, seriesIndex: at });
}

/** `part`, a mark pressed on a chart of `data`, with the index of its series. */
export function pickChartPart(
	data: ChartSeriesIndexes | undefined,
	part: ChartPartRef,
): ChartPartRef {
	const idx = data?.series[part.seriesIndex]?.idx;
	return idx === undefined ? part : { ...part, seriesIdx: idx };
}

/** The picked mark at the position its series has in `data` now, or `null` without one. */
export function currentChartPart(
	data: ChartSeriesIndexes | undefined,
	part: ChartPartRef | null | undefined,
): ChartPartRef | null {
	if (!part || !data) return part ?? null;
	const at = currentPosition(data, part.seriesIndex, part.seriesIdx);
	if (at === undefined) return null;
	return at === part.seriesIndex ? part : { ...part, seriesIndex: at };
}
