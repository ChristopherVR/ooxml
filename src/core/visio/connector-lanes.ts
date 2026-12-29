import { spreadsLines } from './connector-route-sides';

/**
 * The places Visio gives lines that would lie on each other, as numbers. Recorded from Visio 16
 * with `scripts/office/visio/record-visio-connector-lanes.ps1` (`connector-lanes-native.json`).
 * Every list is bounded, whatever the page cells say.
 */

const EPSILON = 1e-6;
/** The most places looked at for one run. */
export const VISIO_LANE_LIMIT = 64;
/** How often a line's space is halved; a 32nd of it is the finest Visio was recorded using. */
const HALVINGS = 8;
/** A page's space between lines is only kept down to about this share of itself on a side. */
const SIDE_SHARE = 0.55;
/** What the first line leaves free on the other side: this much, or this share of a short way. */
const FAR_ROOM = 0.125;
const FAR_SHARE = 0.4;
/** Lines that run beside each other for less than this share of the avenue are parted outwards. */
const SHORT_RUN = 5 / 6;

/** `x`: between a left and a right side, so the middle run is upright. `y`: between top and bottom. */
export type VisioLaneAxis = 'x' | 'y';

interface LaneStyle {
	/** `right-angle` and `flow` part their lines; the simple styles (`middle`, `avenue`) never do. */
	kind: 'right-angle' | 'flow' | 'middle' | 'avenue';
	/** The turn is measured from the end of the line, not from its begin. */
	fromEnd: boolean;
	/** What Separate lines means when the page leaves it to the style: lines that share a shape too. */
	related: boolean;
}

/**
 * How a routing style (`RouteStyle`, `ShapeRouteStyle`) places the middle run of a line, or
 * undefined for a style that draws straight lines.
 * https://learn.microsoft.com/office/client-developer/visio/routestyle-cell-page-layout-section
 */
export function visioLaneStyle(
	style: number,
	axis: VisioLaneAxis,
	/** The shapes are above each other: see `visioFacing`. */
	above = false,
): LaneStyle | undefined {
	if (style === 0 || style === 1) return { kind: 'right-angle', fromEnd: false, related: true };
	if (style >= 17 && style <= 20) return { kind: 'middle', fromEnd: false, related: false };
	if (style === 21 || style === 22)
		return { kind: 'avenue', fromEnd: axis === 'y', related: false };
	if (![3, 4, 5, 6, 9, 10, 11, 12, 13].includes(style)) return undefined;
	return axis === 'x'
		? {
				kind: 'flow',
				fromEnd: style === 4 || style === 11,
				related: spreadsLines(style, axis),
			}
		: {
				kind: 'flow',
				fromEnd: style === 3 || style === 10 || (style !== 5 && style !== 12 && !above),
				related: spreadsLines(style, axis),
			};
}

export interface VisioLaneSettings {
	/** LineToLine, AvenueSize and BlockSize of the page across the run, in drawing inches. */
	line: number;
	avenue: number;
	block: number;
	/** The distance between the two sides. */
	across: number;
	/** The coordinate grows from the side the lane is measured from. */
	increasing: boolean;
	/** Where the run goes along itself: up or right. Only the right-angle style looks at it. */
	rising: boolean;
}

/**
 * Where the first line turns, measured from its side: half an avenue, halved again until the other
 * side has room.
 */
export function visioFirstLane(kind: LaneStyle['kind'], settings: VisioLaneSettings): number {
	const { across, avenue } = settings;
	if (kind === 'middle') return across / 2;
	const most = across - Math.min(FAR_ROOM, FAR_SHARE * across) + EPSILON;
	let first = avenue / 2;
	for (let halving = 0; halving < HALVINGS && first > most; halving++) first /= 2;
	return Math.min(first, most);
}

/**
 * The distances from its side at which a line may turn, best first. The right-angle style then goes towards the side, a line's space at a time, for a line
 * that runs up or right, and away from it otherwise, or when the lines run beside each other for a
 * short way only (`shared`). The flowchart, tree and network styles go both ways. When a step is
 * used up, half of it follows, then a quarter.
 */
export function visioLanes(
	kind: LaneStyle['kind'],
	settings: VisioLaneSettings,
	shared: number,
): number[] {
	const first = visioFirstLane(kind, settings);
	const lanes = [first];
	if (kind === 'middle' || kind === 'avenue' || !(settings.line > 0) || !(first > 0)) return lanes;
	const short = first < settings.avenue / 2 - EPSILON;
	const inwards =
		kind === 'right-angle' && settings.rising && (short || shared > SHORT_RUN * settings.avenue);
	const outwards = kind === 'right-angle' && !inwards;
	const farthest = first + settings.block / 2;
	// What the far edge keeps free, in steps: more on the low side of the page.
	const margin = settings.increasing ? 0.5 : 1;
	for (let halving = 0; halving < HALVINGS && lanes.length < VISIO_LANE_LIMIT; halving++) {
		const step = settings.line / 2 ** halving;
		// Every second place is known from the step before, so this many counts reach the limit.
		for (let count = 1; count <= 2 * VISIO_LANE_LIMIT; count++) {
			const near = !outwards && first - count * step >= step - EPSILON;
			const far =
				!inwards &&
				farthest / step - count >= margin &&
				settings.across - first - count * step >= step - EPSILON;
			if (!near && !far) break;
			const steps = settings.increasing ? [count, -count] : [-count, count];
			for (const offset of steps) {
				if (offset > 0 ? !far : !near) continue;
				const lane = first + offset * step;
				if (!lanes.some((known) => Math.abs(known - lane) < EPSILON)) lanes.push(lane);
			}
			if (lanes.length >= VISIO_LANE_LIMIT) break;
		}
	}
	return lanes;
}

/** A free stretch of a side, from its low to its high end. */
export interface VisioLaneBand {
	low: number;
	high: number;
}

/** The parts of a stretch that no box covers, cut by the `boxes` across it. */
export function visioFreeBands(
	stretch: VisioLaneBand,
	boxes: readonly VisioLaneBand[],
): VisioLaneBand[] {
	const bands: VisioLaneBand[] = [];
	let low = stretch.low;
	for (const box of [...boxes].sort((a, b) => a.low - b.low)) {
		if (box.high <= low) continue;
		if (box.low >= stretch.high) break;
		if (box.low - low > EPSILON) bands.push({ low, high: box.low });
		low = Math.max(low, box.high);
	}
	if (stretch.high - low > EPSILON) bands.push({ low, high: stretch.high });
	return bands;
}

/**
 * Where straight lines between two sides without connection points lie: the middle of the shared
 * stretch, then halves, quarters and eighths of half the stretch and a line's space. Of several
 * stretches between shapes, the place with the most room comes first.
 */
export function visioSideLanes(
	stretch: VisioLaneBand,
	bands: readonly VisioLaneBand[],
	line: number,
	upright: boolean,
): number[] {
	const middle = (stretch.low + stretch.high) / 2;
	const found: { at: number; room: number }[] = [];
	for (const { low, high } of bands) {
		const centre = (low + high) / 2;
		const reach = (high - low + line) / 2;
		found.push({ at: centre, room: reach });
		// Horizontal lines go down first and upright ones right, in a part of the side inwards first.
		const inwards =
			Math.abs(middle - centre) < EPSILON ? (upright ? 1 : -1) : Math.sign(middle - centre);
		for (let parts = 2; parts <= 16; parts *= 2) {
			const room = reach / parts;
			if (room < SIDE_SHARE * line - EPSILON) break;
			for (let at = 1; at < parts; at += 2) {
				const sign = ((parts - 1 - at) / 2) % 2 ? -inwards : inwards;
				for (const offset of [sign * at * room, -sign * at * room])
					if (centre + offset > low && centre + offset < high)
						found.push({ at: centre + offset, room });
			}
		}
	}
	return found
		.sort((a, b) => b.room - a.room)
		.slice(0, VISIO_LANE_LIMIT)
		.map(({ at }) => at);
}

/**
 * The shares of half a side at which an end of a line with one bend leaves a shape without
 * connection points, best first; positive is towards the other shape.
 */
export const VISIO_ELBOW_LANES: readonly number[] = [
	0,
	1 / 2,
	-1 / 2,
	3 / 4,
	1 / 4,
	-1 / 4,
	-3 / 4,
	...[8, 16].flatMap((parts) =>
		Array.from({ length: parts }, (_, index) => (parts - 1 - 2 * index) / parts),
	),
];
