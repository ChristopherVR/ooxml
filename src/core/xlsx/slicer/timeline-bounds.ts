// Kept free of the pivot engine: the collaboration entry loads this module.
import type { PivotTable, SlicerBook, TimelineCache } from '../model';
import { serialToIso } from '../pivot/iso-dates';
import { boundsOfSerialRange } from './timeline-periods';

/** The first and last date of a field in the source, before any report or timeline filter. */
export function timelineSpan(pivot: PivotTable, field: string): [number, number] | undefined {
	const column = pivot.fields.indexOf(field);
	let earliest = Infinity;
	let latest = -Infinity;
	for (const record of pivot.records) {
		const value = record[column];
		if (typeof value !== 'number') continue;
		earliest = Math.min(earliest, value);
		latest = Math.max(latest, value);
	}
	return earliest > latest ? undefined : [earliest, latest];
}

export const boundsOfSpan = ([earliest, latest]: [number, number], date1904: boolean) =>
	boundsOfSerialRange(serialToIso(earliest, date1904), serialToIso(latest, date1904));

/** Sets the bounds of a timeline cache, and brings its timelines back into view. */
export function setTimelineBounds(
	book: SlicerBook,
	cache: TimelineCache,
	bounds: TimelineCache['bounds'],
): void {
	cache.bounds = bounds;
	for (const view of book.timelines)
		if (
			view.cache === cache.name &&
			view.scrollPosition &&
			(view.scrollPosition < bounds.start || view.scrollPosition >= bounds.end)
		)
			view.scrollPosition = bounds.start;
}
