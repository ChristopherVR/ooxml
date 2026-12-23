// What slicers and timelines select is not shared as part of them (`collab/slicer-spec.ts`): it is
// the filter of the PivotTables they are connected to. After such a report changed, each peer's own
// ones follow it, so nothing a peer says about a selection has to be trusted.
import type { PivotTable, SlicerBook, SlicerCache, TimelineCache, Workbook } from '../model';
import { cacheData } from '../pivot/cache-data';
import { pivotDateFilters } from '../pivot/date-filters';
import { isoToSerial, serialToIso } from '../pivot/iso-dates';
import { cloneBook } from './book';
import { slicerPivotTargets } from './targets';
import { boundsOfSpan, setTimelineBounds, timelineSpan } from './timeline-bounds';

/**
 * Whether a timeline can hold the day of a serial: a real date up to 31 December 9999. The 1900
 * system counts a day before 1 January 1900 (0) and a 29 February 1900 (60) that never were.
 */
export const isDay = (serial: number, date1904: boolean): boolean =>
	Number.isInteger(serial) &&
	(date1904
		? serial >= 0 && serial <= 2_957_003
		: serial >= 1 && serial !== 60 && serial <= 2_958_465);

/** Both reports have the same source and no cache id that says they are apart. */
const compatible = (a: PivotTable, b: PivotTable): boolean =>
	a.source === b.source &&
	(a.cacheId === undefined || b.cacheId === undefined || a.cacheId === b.cacheId);

/** The text two reports on one cache have in common, made once per report. */
function dataTexts(): (pivot: PivotTable) => string {
	const texts = new Map<PivotTable, string>();
	return (pivot) => {
		const text = texts.get(pivot) ?? cacheData(pivot);
		texts.set(pivot, text);
		return text;
	};
}

const pivotsOf = (workbook: Workbook): PivotTable[] =>
	workbook.sheets.flatMap((sheet) => sheet.pivotTables ?? []);

/**
 * How a slicer or timeline with the identity `id` connects to its reports now, or undefined when
 * that stays as it is. A report that came from the room without a cache or an identity gets those
 * of the others, but only when it really shares their cache: a report that reuses the name of a
 * deleted one can have another source. Reports that had both stay connected while their data
 * differs (one was refreshed before the other); a save then keeps the first ones together.
 */
function reconnect(
	workbook: Workbook,
	cache: SlicerCache | TimelineCache,
	id: number,
	dataOf: (pivot: PivotTable) => string,
) {
	const targets = slicerPivotTargets(workbook, cache);
	const usable = targets.filter(({ pivot }) => pivot.fields.includes(cache.sourceName));
	const holder = (
		usable.find(({ pivot }) => pivot.slicerCacheId === id) ??
		usable.find(({ pivot }) => pivot.slicerCacheId !== undefined) ??
		usable[0]
	)?.pivot;
	if (!holder) return undefined;
	const shared = holder.slicerCacheId ?? id;
	const joins = (pivot: PivotTable): boolean =>
		pivot === holder ||
		(compatible(holder, pivot) &&
			((pivot.slicerCacheId !== undefined &&
				pivot.slicerCacheId === holder.slicerCacheId &&
				pivot.cacheId !== undefined &&
				pivot.cacheId === holder.cacheId) ||
				dataOf(pivot) === dataOf(holder)));
	if (
		holder.slicerCacheId === undefined &&
		pivotsOf(workbook).some((other) => other.slicerCacheId === shared && !joins(other))
	)
		return undefined;
	const joined = targets.filter(({ pivot }) => joins(pivot));
	const together = new Set(joined);
	if (joined.some(({ pivot }) => (pivot.slicerCacheId ?? shared) !== shared)) return undefined;
	const known = joined.find(({ pivot }) => pivot.cacheId !== undefined)?.pivot.cacheId;
	const cacheId =
		known ??
		(joined.length > 1
			? Math.max(-1, ...pivotsOf(workbook).map((pivot) => pivot.cacheId ?? -1)) + 1
			: undefined);
	for (const { pivot } of joined) {
		pivot.slicerCacheId = shared;
		if (cacheId !== undefined) pivot.cacheId = cacheId;
	}
	const apart = targets.filter((target) => !together.has(target));
	for (const { pivot } of apart) if (pivot.slicerCacheId === shared) delete pivot.slicerCacheId;
	return shared === id && !apart.length ? undefined : { id: shared, apart };
}

type Connection = NonNullable<ReturnType<typeof reconnect>>;

/** The connections without the reports that no longer share the cache. */
function without(refs: TimelineCache['pivots'], { apart }: Connection): TimelineCache['pivots'] {
	const gone = new Set(apart.map(({ sheet, pivot }) => `${sheet.sheetId}:${pivot.name}`));
	return refs.filter((ref) => !gone.has(`${ref.tabId}:${ref.name}`));
}

/**
 * Sets the range and bounds of every timeline to what its reports agree on, and keeps slicers and
 * timelines connected to a report that came from the room with another cache identity (or none).
 * One whose reports disagree, or whose range is no date range, stays as it is.
 */
export function followSharedReports(workbook: Workbook): void {
	const book = workbook.slicers;
	if (!book) return;
	const { date1904 } = workbook;
	let next: SlicerBook | undefined;
	const dataOf = dataTexts();
	const edit = (): SlicerBook => (next ??= cloneBook(workbook));
	book.caches.forEach((cache, i) => {
		if (cache.source.kind !== 'pivot') return;
		const change = reconnect(workbook, cache, cache.source.pivotCacheId, dataOf);
		const own = change && edit().caches[i]?.source;
		if (change && own?.kind === 'pivot') {
			own.pivotCacheId = change.id;
			own.pivots = without(own.pivots, change);
		}
		// The part lists the selected items, so a report to rewrite takes its slicers with it.
		if (!book.dirty && slicerPivotTargets(workbook, cache).some(({ pivot }) => pivot.dirty)) edit();
	});
	book.timelineCaches.forEach((original, i) => {
		const change = reconnect(workbook, original, original.pivotCacheId, dataOf);
		if (change) {
			const own = edit().timelineCaches[i]!;
			own.pivotCacheId = change.id;
			own.pivots = without(own.pivots, change);
		}
		const cache = (next ?? book).timelineCaches[i]!;
		const targets = slicerPivotTargets(workbook, cache);
		const [first] = targets;
		if (!first || targets.length !== cache.pivots.length) return;
		const span = timelineSpan(first.pivot, cache.sourceName);
		if (span?.every((serial) => isDay(Math.floor(serial), date1904))) {
			const bounds = boundsOfSpan(span, date1904);
			// The year after the last one still has to be a year of four digits.
			if (
				bounds.end.length === cache.bounds.end.length &&
				(bounds.start !== cache.bounds.start || bounds.end !== cache.bounds.end)
			)
				setTimelineBounds(edit(), edit().timelineCaches[i]!, bounds);
		}
		const ranges = targets.map(({ pivot }) =>
			pivotDateFilters(pivot).find((entry) => entry.field === cache.sourceName),
		);
		const [range] = ranges;
		if (ranges.some((other) => other?.start !== range?.start || other?.end !== range?.end)) return;
		const day = (iso: string | undefined) =>
			iso === undefined ? undefined : Math.floor(isoToSerial(iso, date1904) ?? -1);
		if (day(cache.selection?.start) === range?.start && day(cache.selection?.end) === range?.end)
			return;
		if (
			range &&
			!(isDay(range.start, date1904) && isDay(range.end, date1904) && range.start <= range.end)
		)
			return;
		const entry = edit().timelineCaches[i]!;
		if (range) {
			entry.selection = {
				start: serialToIso(range.start, date1904),
				end: serialToIso(range.end, date1904),
			};
			entry.filterType = 'dateBetween';
		} else {
			delete entry.selection;
			entry.filterType = 'unknown';
		}
	});
	if (!next) return;
	next.dirty = true;
	workbook.slicers = next;
}
