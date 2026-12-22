// Saves chart data whose series the chart part lists in another order.
//
// Joining chart groups moves series in the part (`joinChartGroups`), and a save normally puts the
// chart data in the part's order. While a session is shared (`PptxHandlerSaveOptions.sharedSession`)
// the data keeps its order instead, so the save publishes no new one: a peer that saves from the
// file it opened pairs the room's series with that file by position. The saved state then holds
// both orders, and every save works on a copy of the data in the part's order.
//
// Everything here goes by `c:idx`. Data whose series do not have an index of their own is left in
// the order the save gives it, and the save does not join its groups (`keepSeriesOrder`).
import type { PptxChartData, PptxChartSeries, PptxChartStructureEdit } from '../../types';
import { keepsSeriesOrder, reorderChartDataSeries } from '../../utils/chart-series-order';

/** The `c:idx` of each series, as the chart data lists them and as the saved part does. */
export interface ChartSeriesListing {
	readonly live: readonly number[];
	readonly part: readonly number[];
}

/** The index of each series, or `undefined` when one has none or shares it. */
export function chartSeriesIds(
	series: readonly { readonly idx?: number | undefined }[],
): number[] | undefined {
	const ids = series.flatMap(({ idx }) => (idx === undefined ? [] : [idx]));
	return ids.length === series.length && new Set(ids).size === ids.length ? ids : undefined;
}

/** Whether the ids both lists hold come in the same order in each. */
function sameSequence(ids: readonly number[], listed: readonly number[]): boolean {
	const held = new Set(ids);
	const expected = listed.filter((id) => held.has(id));
	const known = new Set(expected);
	return ids.filter((id) => known.has(id)).every((id, at) => id === expected[at]);
}

/** Where a series the listing does not know goes: Chart Filters restores one by its plot order. */
const plotOrder = (series: PptxChartSeries, at: number): number => series.order ?? series.idx ?? at;

/**
 * The position in `series` of each series as the part lists them, or `undefined` when the data no
 * longer follows the listing (its series were moved, or do not have an index each).
 */
export function partSeriesOrder(
	series: readonly PptxChartSeries[],
	listing: ChartSeriesListing,
): number[] | undefined {
	const known = series.filter(({ idx }) => idx !== undefined);
	const ids = chartSeriesIds(known);
	if (!ids || !sameSequence(ids, listing.live)) return undefined;
	const rank = new Map(listing.part.map((id, at) => [id, at]));
	const positions = series.map((_, at) => at);
	const listed = positions.filter((at) => rank.has(series[at]!.idx ?? NaN));
	const order = listed.sort((a, b) => rank.get(series[a]!.idx!)! - rank.get(series[b]!.idx!)!);
	for (const at of positions) {
		const item = series[at]!;
		if (item.idx === undefined || rank.has(item.idx)) continue;
		const next = order.findIndex((other) => plotOrder(series[other]!, other) > plotOrder(item, at));
		order.splice(next < 0 ? order.length : next, 0, at);
	}
	// Series added in the editor come last in both.
	return [...order, ...positions.filter((at) => series[at]!.idx === undefined)];
}

/** `edits`, which name series by their position in the data, as positions in the part. */
export function partStructureEdits(
	edits: readonly PptxChartStructureEdit[],
	listing: ChartSeriesListing,
): PptxChartStructureEdit[] | undefined {
	const live = [...listing.live];
	const part = [...listing.part];
	let added = 0;
	const moved: PptxChartStructureEdit[] = [];
	for (const edit of edits) {
		if (edit.kind === 'add-series') {
			// No series has a negative index, so it names a new one here.
			added--;
			live.push(added);
			part.push(added);
			moved.push(edit);
		} else if (edit.kind === 'remove-series') {
			const id = live[edit.series];
			const at = id === undefined ? -1 : part.indexOf(id);
			if (at < 0) return undefined;
			live.splice(edit.series, 1);
			part.splice(at, 1);
			moved.push({ ...edit, series: at });
		} else moved.push(edit);
	}
	return moved;
}

/** Chart data being saved: `live` is the editor's, `work` what the writers read and change. */
export interface PendingChartSave {
	readonly live: PptxChartData;
	readonly work: PptxChartData;
	/** The `c:idx` of each series of `live` when the save began. */
	readonly ids: readonly (number | undefined)[];
}

/**
 * Begins a save of `live`. `listing` is that of the saved state it was edited from. Without one,
 * outside a shared session, the writers work on the data itself, as they always have.
 */
export function beginChartSave(
	live: PptxChartData,
	listing: ChartSeriesListing | undefined,
	shared: boolean,
): PendingChartSave {
	const ids = live.series.map(({ idx }) => idx);
	const order = listing && partSeriesOrder(live.series, listing);
	if (!shared && !listing) return { live, work: live, ids };
	const work = { ...live };
	if (order && !keepsSeriesOrder(order)) reorderChartDataSeries(work, order);
	if (listing && work.structureEdits) {
		const edits = partStructureEdits(work.structureEdits, listing);
		if (edits) work.structureEdits = edits;
		else delete work.structureEdits;
	}
	return { live, work, ids };
}

/**
 * The position in `written` of each series as the live data lists them (`ids`), series the save gave
 * an index last, or `undefined` when they cannot be told apart.
 */
function liveSeriesOrder(
	ids: readonly (number | undefined)[],
	written: readonly number[],
): number[] | undefined {
	const known = new Set(ids);
	const fresh = written.flatMap((id, at) => (known.has(id) ? [] : [at]));
	const order = ids.map((id) => (id === undefined ? fresh.shift() : written.indexOf(id)));
	if (order.length !== written.length || fresh.length > 0) return undefined;
	return order.every((at): at is number => at !== undefined && at >= 0) ? order : undefined;
}

/**
 * Ends a save: gives the live data what the writers made of it. `saved` tells whether that made a
 * new state of the part. While the session is `shared`, and after a save that wrote nothing, the live data keeps
 * the order it had; otherwise it takes the part's. Returns the listing of the state the save made,
 * when the two orders differ.
 */
export function endChartSave(
	{ live, work, ids }: PendingChartSave,
	saved: boolean,
	shared: boolean,
): ChartSeriesListing | undefined {
	if (work === live) return undefined;
	let listing: ChartSeriesListing | undefined;
	if (!saved) {
		// The same series, at most in another order: the live order comes back with what counts in it.
		const held = new Set(live.series);
		if (work.series.length === held.size && work.series.every((series) => held.has(series)))
			for (const key of ['series', 'style', 'elementFormats'] as const)
				if (live[key] !== undefined) Object.assign(work, { [key]: live[key] });
		// The recorded edits still count positions of the live data.
		if (work.structureEdits && live.structureEdits) work.structureEdits = live.structureEdits;
	} else if (shared) {
		const part = chartSeriesIds(work.series);
		const back = part && liveSeriesOrder(ids, part);
		if (part && back && !keepsSeriesOrder(back)) {
			reorderChartDataSeries(work, back);
			listing = { live: back.map((at) => part[at]!), part };
		}
	}
	const from = work as unknown as Record<string, unknown>;
	const to = live as unknown as Record<string, unknown>;
	const keys = Object.keys(from);
	// The recorded state is compared as JSON, so the order of the members counts. Data the save did
	// not change is not written to: a framework may watch it.
	if (keys.join() !== Object.keys(to).join()) for (const key of Object.keys(to)) delete to[key];
	for (const key of keys) if (!(key in to) || to[key] !== from[key]) to[key] = from[key];
	return listing;
}
