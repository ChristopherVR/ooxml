import type { VisioTabStop } from './shape-sections-types';

/** Visio's default tab spacing (DefaultTabStop) in inches, used past the last explicit stop. */
export const VISIO_DEFAULT_TAB_SPACING = 0.5;

/** The text after one tab character (the first segment is the text before any tab). */
export interface VisioTabSegment {
	/** Advance width of the segment's text in inches. */
	width: number;
	/** Width of the text before its first decimal point, or the whole width when it has none. */
	decimal: number;
}

/**
 * The stop a tab whose text so far ends at `at` goes to, both from the origin of the stops. Visio
 * leaves out the stops past `end`, the right edge of the text (`tab-edge-native.md`).
 */
export function visioTabStop(
	tabs: readonly VisioTabStop[],
	at: number,
	spacing = VISIO_DEFAULT_TAB_SPACING,
	end = Infinity,
): VisioTabStop {
	return (
		tabs.find((stop) => stop.position > at + 1e-9 && stop.position <= end + 1e-9) ?? {
			// A drawing may set the spacing to 0: its tabs take no room.
			position: spacing > 0 ? (Math.floor(at / spacing + 1e-9) + 1) * spacing : at,
			align: 'left',
		}
	);
}

/**
 * Where the text after a tab starts: at a left stop, around a centre stop, ending at a right stop
 * or with its decimal point at a decimal one, but never before `edge`, the end of the text so far.
 * At the last three, text that would go past `end` moves back until it ends there.
 */
export function visioTabPlace(
	stop: VisioTabStop,
	segment: VisioTabSegment,
	edge: number,
	end = Infinity,
): number {
	const before = {
		left: 0,
		center: segment.width / 2,
		right: segment.width,
		decimal: segment.decimal,
	};
	const place = stop.position - before[stop.align];
	return Math.max(stop.align === 'left' ? place : Math.min(place, end - segment.width), edge);
}

/**
 * Where each segment of a tabbed line starts. `origin` is the left edge tab positions are measured
 * from and `start` where the line's first segment begins (both on the same axis). A tab advances
 * to the next stop to the right of the text so far: an explicit stop of the paragraph, then the
 * default spacing. Left stops start the text there, centre stops centre it, right stops end it
 * there and decimal stops put the decimal point there; text that would start before the end of the
 * previous segment follows it directly. The room of the line ends at `end`, from `origin`.
 */
export function visioTabStarts(
	segments: readonly VisioTabSegment[],
	tabs: readonly VisioTabStop[] = [],
	origin = 0,
	start = 0,
	spacing = VISIO_DEFAULT_TAB_SPACING,
	end = Infinity,
): number[] {
	const starts: number[] = [];
	let cursor = start - origin;
	segments.forEach((segment, index) => {
		const x =
			index > 0
				? visioTabPlace(visioTabStop(tabs, cursor, spacing, end), segment, cursor, end)
				: start - origin;
		starts.push(origin + x);
		cursor = x + segment.width;
	});
	return starts;
}
