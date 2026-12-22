/**
 * The series order a save may change: joining chart groups that were not neighbours moves series in
 * the part (`joinChartGroups`), and the chart data has to follow, since edits, baselines and format
 * records address series by position.
 *
 * @module utils/chart-series-order
 */
import type { PptxChartData } from '../types';
import { chartFormatTargetKey, parseChartFormatTargetKey } from './chart-element-format-keys';

/**
 * Where each series of `after` was in `before`, both given as `c:idx` lists, or `undefined` when
 * the order did not change or the lists do not hold the same series.
 */
export function movedSeriesOrder(
	before: readonly (number | undefined)[],
	after: readonly (number | undefined)[],
): number[] | undefined {
	if (before.length !== after.length) return undefined;
	const positions = new Map<number | undefined, number[]>();
	before.forEach((id, at) => {
		const held = positions.get(id);
		if (held) held.push(at);
		else positions.set(id, [at]);
	});
	// Taken from the end, so series sharing an index keep their order.
	for (const held of positions.values()) held.reverse();
	const order: number[] = [];
	for (const id of after) {
		const at = positions.get(id)?.pop();
		if (at === undefined) return undefined;
		order.push(at);
	}
	return order.some((at, position) => at !== position) ? order : undefined;
}

/** Whether `order` leaves every series where it is. */
export const keepsSeriesOrder = (order: readonly number[]): boolean =>
	order.every((from, to) => from === to);

/**
 * The order that lists the series of `indexes` (the `c:idx` of each data series) as a part with
 * these chart groups can: group by group, inside a group as `indexes` lists them, and new series
 * (without an index) last. `undefined` when the indexes do not identify every known series.
 *
 * Data published after a save joined groups lists its series as that part does, while the part it
 * is written over may still have the groups apart: a series only moves within its own group.
 */
export function orderWithinGroups(
	groups: readonly (readonly (number | undefined)[])[],
	indexes: readonly (number | undefined)[],
): number[] | undefined {
	const groupOf = new Map<number, number>();
	for (const [group, members] of groups.entries())
		for (const index of members) {
			if (index === undefined || Number.isNaN(index) || groupOf.has(index)) return undefined;
			groupOf.set(index, group);
		}
	const known = indexes.filter((index) => index !== undefined);
	if (!known.length || new Set(known).size !== known.length) return undefined;
	if (known.some((index) => !groupOf.has(index))) return undefined;
	const rank = (at: number) => {
		const index = indexes[at];
		return index === undefined ? groups.length : groupOf.get(index)!;
	};
	return indexes.map((_, at) => at).sort((a, b) => rank(a) - rank(b) || a - b);
}

/**
 * Puts the series of `chart`, and the format records and legend entries that name them by position,
 * in `order`.
 */
export function reorderChartDataSeries(chart: PptxChartData, order: readonly number[]): void {
	if (order.length !== chart.series.length) return;
	chart.series = order.map((at) => chart.series[at]!);
	const moved = new Map(order.map((from, to) => [from, to]));
	if (chart.style?.legendEntries)
		chart.style = {
			...chart.style,
			legendEntries: chart.style.legendEntries.map((entry) => ({
				...entry,
				index: moved.get(entry.index) ?? entry.index,
			})),
		};
	if (!chart.elementFormats) return;
	chart.elementFormats = Object.fromEntries(
		Object.entries(chart.elementFormats).map(([key, format]) => {
			const target = parseChartFormatTargetKey(key);
			if (target?.kind !== 'series' && target?.kind !== 'dataLabels') return [key, format];
			const to = target.seriesIndex === undefined ? undefined : moved.get(target.seriesIndex);
			return [
				to === undefined ? key : chartFormatTargetKey({ ...target, seriesIndex: to }),
				format,
			];
		}),
	);
}
