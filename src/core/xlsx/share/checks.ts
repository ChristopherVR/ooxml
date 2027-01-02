// Checks of what a peer sent of a drawing. A leaf module: the workbook entry, which has the readers
// and writers these objects need, must not load Yjs.
import type { DrawingAnchor } from '../model';

export const isRecord = (value: unknown): value is Record<string, unknown> =>
	typeof value === 'object' && value !== null && !Array.isArray(value);

export const isNumber = (v: unknown, min: number, max: number): v is number =>
	typeof v === 'number' && Number.isFinite(v) && v >= min && v <= max;

export const isWhole = (v: unknown, min: number, max: number): v is number =>
	isNumber(v, min, max) && Number.isInteger(v);

const MAX_OFFSET = 1e9;
const isMarker = (raw: unknown): boolean =>
	isRecord(raw) &&
	isWhole(raw.row, 0, 1_048_575) &&
	isWhole(raw.col, 0, 16_383) &&
	isNumber(raw.colOffset, -MAX_OFFSET, MAX_OFFSET) &&
	isNumber(raw.rowOffset, -MAX_OFFSET, MAX_OFFSET);

/** A place on a sheet and nothing else. */
export const isAnchor = (raw: unknown): raw is DrawingAnchor =>
	isRecord(raw) &&
	Object.keys(raw).every((key) => key === 'from' || key === 'to' || key === 'ext') &&
	isMarker(raw.from) &&
	(raw.to === undefined || isMarker(raw.to)) &&
	(raw.ext === undefined ||
		(isRecord(raw.ext) && isNumber(raw.ext.cx, 0, 1e12) && isNumber(raw.ext.cy, 0, 1e12)));

/** Whether every field of `raw` is one of `fields`, each with its check. */
export const hasOnly = (
	raw: Record<string, unknown>,
	fields: Record<string, (value: unknown) => boolean>,
): boolean =>
	Object.entries(raw).every(([key, value]) => Object.hasOwn(fields, key) && fields[key]!(value));

/** What `read` gives; undefined when something a peer wrote makes it fail. */
export function attempt<T>(read: () => T): T | undefined {
	try {
		return read();
	} catch {
		return undefined;
	}
}

/** What `jsonText` gives for a value that JSON cannot hold. */
const NOT_JSON = '\0';

/**
 * A value of a room as JSON. A peer can write what JSON has no words for, such as a BigInt, where
 * `JSON.stringify` throws: all of those have one text here, which no other value has.
 */
export function jsonText(value: unknown): string | undefined {
	try {
		return JSON.stringify(value);
	} catch {
		return NOT_JSON;
	}
}

export const isJson = (value: unknown): boolean => jsonText(value) !== NOT_JSON;

export const sameJson = (a: unknown, b: unknown): boolean => {
	const text = jsonText(a);
	return a === b || (text !== NOT_JSON && text === jsonText(b));
};

const REFERENCE =
	/^=?(?:(?:'(?:[^'[\]:\\/?*]|''){1,64}'|[^\s'!"[\](),;:\\/?*|]{1,64})!)?(?:#REF!|[$.\w\p{L}\p{N}\\?]{1,255}(?::[$.\w]{1,16})?)$/u;
/** How a control goes with the cells where it does not do both; see `FormControlObject`. */
export const isFit = (v: unknown): v is 'oneCell' | 'absolute' =>
	v === 'oneCell' || v === 'absolute';

/** A cell, a range or a name of this workbook, as a formula names one: no other file, no DDE. */
export const isReference = (value: unknown): value is string =>
	typeof value === 'string' && REFERENCE.test(value);

const CELL_LINK =
	/^=?(?:(?:'(?:[^'[\]:\\/?*]|''){1,64}'|[^\s'!"[\](),;:\\/?*|]{1,64})!)?[$.\w]{1,255}$/;
/** The cell or name of this workbook that a shape shows the text of. */
export const isCellLink = (value: unknown): value is string =>
	typeof value === 'string' && CELL_LINK.test(value);

/** One of `words`. */
export const isOneOf =
	(...words: readonly unknown[]) =>
	(value: unknown): boolean =>
		words.includes(value);
