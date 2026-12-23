/**
 * number-ranges.ts: how large a number of the model may be when somebody else wrote it.
 *
 * The largest number an attribute of a presentation can state is a coordinate (`ST_Coordinate`, in
 * EMU), so no size, angle, share, count or time of a file is larger, whatever its unit. A number
 * that a shared room brings is held to the same, and to the schema's own range where the number
 * decides how much is drawn. The values of a chart are any number (`xsd:double`).
 */
import { EMU_PER_PIXEL } from '../../../units/constants';
import { isNumberField, withFiniteGeometry } from './number-fields';

/** `ST_Coordinate`: from -27273042329600 to 27273042316900. */
const LARGEST = 27_273_042_329_600;
const LARGEST_PX = LARGEST / EMU_PER_PIXEL;
/** `ST_Angle` holds 60,000ths of a degree in 32 bits. */
const LARGEST_DEGREES = 2 ** 31 / 60_000;
/** `ST_TextFontSize`: 4,000 points, in pixels, rounded up. */
const LARGEST_FONT = Math.ceil((4000 * 96) / 72);

type Range = readonly [least: number, most: number];

const ANY: Range = [-Number.MAX_VALUE, Number.MAX_VALUE];

const RANGES: ReadonlyMap<string, Range> = new Map<string, Range>([
	// `ST_TextBulletStartAtNum`: a letter list repeats its letter once for every 26 of these.
	['autoNumStartAt', [0, 32_767]],
	['fontSize', [0, LARGEST_FONT]],
	['endParaFontSize', [0, LARGEST_FONT]],
	['rubyFontSize', [0, LARGEST_FONT]],
	['defaultCellFontSize', [0, LARGEST_FONT]],
	['titleFontSize', [0, LARGEST_FONT]],
	// Repeated or waited for without an end.
	['repeatCount', [0, Infinity]],
	['repeatDurMs', [0, Infinity]],
	['buildAdvAutoMs', [0, Infinity]],
	// Data, not a size: a chart's, and the clock of an ink stroke.
	['bubbleSizes', ANY],
	['binSize', ANY],
	['splitPos', ANY],
	['inkPointTimestamps', ANY],
]);

const ranges = new Map<string, Range | undefined>();

/** The range of `field`, or `undefined` for one whose name does not say that it is a measure. */
function rangeOf(field: string): Range | undefined {
	if (!ranges.has(field)) {
		// The names come from the room as well, so they are not kept without end.
		if (ranges.size >= 2000) ranges.clear();
		ranges.set(
			field,
			RANGES.get(field) ?? (isNumberField(field) ? [-LARGEST, LARGEST] : undefined),
		);
	}
	return ranges.get(field);
}

/**
 * Whether `value` may stand in `field`. In a field that is not a measure every number may: `NaN`
 * marks a blank in the lists of a chart, `Infinity` a diagram's rule without a limit.
 */
export function isNumberInRange(field: string, value: number): boolean {
	const range = rangeOf(field);
	return !range || (value >= range[0] && value <= range[1]);
}

/** {@link isNumberInRange} for a number written as text (`"12"`, `"210mm"`); a word is none. */
export function isTextInRange(field: string, text: string): boolean {
	const range = rangeOf(field);
	const value = range ? Number.parseFloat(text) : Number.NaN;
	return Number.isNaN(value) || isNumberInRange(field, value);
}

const BOX: readonly (readonly [field: string, most: number, instead: number | undefined])[] = [
	['x', LARGEST_PX, 0],
	['y', LARGEST_PX, 0],
	['width', LARGEST_PX, 0],
	['height', LARGEST_PX, 0],
	['rotation', LARGEST_DEGREES, undefined],
	['skewX', LARGEST_DEGREES, undefined],
	['skewY', LARGEST_DEGREES, undefined],
];

/** {@link withFiniteGeometry} for an element of a room: 0, or no turn, for a number out of range. */
export function withGeometryInRange<T extends object>(
	element: T,
	refuse?: (field: string) => void,
): T {
	let next = withFiniteGeometry(element, refuse) as Record<string, unknown>;
	for (const [field, most, instead] of BOX) {
		const value = next[field];
		if (typeof value !== 'number' || Math.abs(value) <= most) continue;
		next = { ...next, [field]: instead };
		if (instead === undefined) delete next[field];
		refuse?.(field);
	}
	return next as T;
}
