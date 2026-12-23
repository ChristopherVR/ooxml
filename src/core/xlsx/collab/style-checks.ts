// What a format of a room has to be: every field that drawing, comparing or saving it reads is there
// and has its type, so one bad format of a peer cannot stop a load or a save. Cells, rules, filters
// and sorts all use these. Fields of a later build pass.
import { isRecord } from './schema';
import { type Checks, every, isBool, isNum, isText, optional, shape } from './setting-checks';

/** Any number of a format; the reader gives them as the file has them. */
export const isAmount = (v: unknown): boolean => isNum(v, -1e9);
export const isShort = (v: unknown): boolean => isText(v, 255);

export const isColor = shape({
	rgb: (v) => typeof v === 'string' && /^#?(?:[\da-f]{2}){3,4}$/i.test(v),
	theme: isAmount,
	tint: isAmount,
	indexed: isAmount,
	auto: isBool,
});

export const isFont = shape({
	name: isText,
	size: isAmount,
	bold: isBool,
	italic: isBool,
	strike: isBool,
	underline: isShort,
	vertAlign: isShort,
	scheme: isShort,
	family: isAmount,
	color: isColor,
});

const isPattern = shape({ fgColor: isColor, bgColor: isColor });
const isGradient = shape({
	degree: isAmount,
	left: isAmount,
	right: isAmount,
	top: isAmount,
	bottom: isAmount,
	stops: (v) =>
		every(v, 256, (stop) => isRecord(stop) && isAmount(stop.position) && isColor(stop.color)),
});
/** The type says which fields there have to be. */
const isFill = (raw: unknown): boolean =>
	isRecord(raw) &&
	(raw.type === 'pattern'
		? isShort(raw.pattern) && isPattern(raw)
		: raw.type === 'gradient' &&
			isShort(raw.gradient) &&
			raw.stops !== undefined &&
			isGradient(raw));

const isEdge = (raw: unknown): boolean =>
	isRecord(raw) && isShort(raw.style) && optional(raw.color, isColor);

const PARTS: Checks = {
	font: isFont,
	fill: isFill,
	border: shape({
		left: isEdge,
		right: isEdge,
		top: isEdge,
		bottom: isEdge,
		diagonal: isEdge,
		diagonalUp: isBool,
		diagonalDown: isBool,
	}),
	numFmt: isText,
};

/** A differential format, of a conditional rule, a colour filter or a colour sort. */
export const isDxf = shape(PARTS);

const isWhole = shape({
	...PARTS,
	declaredNumFmt: isText,
	cellStyleName: isText,
	alignment: shape({
		horizontal: isShort,
		vertical: isShort,
		wrapText: isBool,
		shrinkToFit: isBool,
		indent: isAmount,
		textRotation: isAmount,
		readingOrder: isAmount,
	}),
	protection: shape({ locked: isBool, hidden: isBool }),
	quotePrefix: isBool,
	pivotButton: isBool,
});
/** The format of a cell has all of its parts. */
export const isFormat = (raw: unknown): boolean =>
	isRecord(raw) && Object.keys(PARTS).every((part) => raw[part] !== undefined) && isWhole(raw);
