/**
 * The selected chart element, remembered by the series' own index (`c:idx`).
 *
 * A Format pane target (`series:1`) and a picked mark name their series by
 * position, and undo, redo and a save that joins chart groups change
 * positions. A pick therefore also keeps the series' index, and every reader
 * asks here for the position the series has now. A series that is gone is not
 * found: the selection falls back to the chart area (or to no mark), never to
 * another series. Where series share an index, only the picked position counts.
 *
 * Drawn marks carry the index too (`withChartPartIndexes`): a save changes the
 * model in place, and the picture on screen keeps the positions it was drawn
 * with until the chart is drawn again.
 *
 * @module render/chart-format/chart-series-selection
 */
import type { PptxChartFormatTargetKey } from 'ooxml-core/pptx';
import { chartFormatTargetKey, parseChartFormatTargetKey } from 'ooxml-core/pptx';

import type { ChartPartRef, ChartViewModel, SvgPrimitive } from '../chart-view-model-types';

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
	/** How many series the chart had, for a key that names a series. */
	seriesCount?: number;
}

/**
 * The position now of the series picked at `position` with index `idx`, or `undefined`. `count` is
 * the number of series there were; without one (a mark) it is taken as unchanged.
 */
function currentPosition(
	data: ChartSeriesIndexes,
	position: number,
	idx: number | undefined,
	count = data.series.length,
): number | undefined {
	const sameCount = count === data.series.length;
	// A series added in this session gets its index from a save, at the position it has.
	if (idx === undefined) return sameCount && data.series[position] ? position : undefined;
	const at = data.series.findIndex((series) => series.idx === idx);
	if (!data.series.some((series, i) => i > at && series.idx === idx))
		return at < 0 ? undefined : at;
	return sameCount && data.series[position]?.idx === idx ? position : undefined;
}

/** Picks `target` of `chart`; an empty key picks the chart area. */
export function pickChartFormatTarget(
	chart: ChartSelectionOwner,
	target: PptxChartFormatTargetKey,
): ChartFormatSelection {
	const parsed = parseChartFormatTargetKey(target);
	const position = parsed && 'seriesIndex' in parsed ? parsed.seriesIndex : undefined;
	const series = position === undefined ? undefined : chart.chartData?.series;
	const idx = series?.[position!]?.idx;
	return {
		elementId: chart.id,
		target: target || 'chartArea',
		...(idx === undefined ? {} : { seriesIdx: idx }),
		...(series ? { seriesCount: series.length } : {}),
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
	const at = currentPosition(
		chart.chartData,
		parsed.seriesIndex,
		selection.seriesIdx,
		selection.seriesCount,
	);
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

/** The series a panel's picker is on. */
export interface ChartSeriesPick {
	position: number;
	idx: number | undefined;
	/** How many series the chart had. */
	count: number;
}

/** Picks the series at `position` of a panel that lists `series`. */
export function pickChartSeries(
	series: ChartSeriesIndexes['series'],
	position: number,
): ChartSeriesPick {
	return { position, idx: series[position]?.idx, count: series.length };
}

/** The position of the picked series in `data` now, or `undefined` once it is gone. */
export function pickedChartSeries(
	data: ChartSeriesIndexes,
	pick: { position: number; idx?: number | undefined; count?: number | undefined },
): number | undefined {
	return currentPosition(data, pick.position, pick.idx, pick.count);
}

/** The position a picker shows: that of the picked series, or the nearest one once it is gone. */
export function shownChartSeries(
	series: ChartSeriesIndexes['series'],
	pick: ChartSeriesPick | null | undefined,
): number {
	if (!pick) return 0;
	const at = currentPosition({ series }, pick.position, pick.idx, pick.count);
	return at ?? Math.max(0, Math.min(pick.position, series.length - 1));
}

/**
 * Where the series a panel shows at `position` of `shown` is in the model's `live` series, or
 * `undefined` when it is gone: a save may reorder them before the panel is drawn again, and an edit
 * must not reach another series.
 */
export function movedChartSeries(
	shown: ChartSeriesIndexes['series'],
	position: number,
	live: ChartSeriesIndexes['series'] | undefined,
): number | undefined {
	if (!live || !shown[position]) return undefined;
	if (shown === live) return position;
	return currentPosition({ series: live }, position, shown[position].idx, shown.length);
}

/** `vm`, drawn from `data`, with every mark carrying the index of its series. */
export function withChartPartIndexes(vm: ChartViewModel, data: ChartSeriesIndexes): ChartViewModel {
	if (data.series.every(({ idx }) => idx === undefined)) return vm;
	const primitives = vm.primitives.map((primitive): SvgPrimitive => {
		if (!('part' in primitive) || !primitive.part) return primitive;
		const part = pickChartPart(data, primitive.part);
		return part === primitive.part ? primitive : { ...primitive, part };
	});
	return { ...vm, primitives };
}
