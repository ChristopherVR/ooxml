/**
 * checked-values.ts: one walk over the values of a model that others can write (a shared document,
 * a model a host saved), which leaves out each text and number that is not allowed in its field.
 */
import { isPictureMap, PICTURE_MAP_ENTRY } from './resource-fields';

/** Deeper than any structure of the model, and shallow enough for every engine's call stack. */
export const MAX_VALUE_DEPTH = 200;

/** Texts and objects read in one walk: far above the largest chart or table. */
const MAX_VALUES = 5_000_000;

/** XML kept as the file had it, which no surface paints from. */
const RAW_FIELD = /^@_|:|xml$|^rawTiming$/iu;

/** Whether `value` is an object literal, of this page or of another realm. */
export function isPlainRecord(value: object): value is Record<string, unknown> {
	const proto: unknown = Object.getPrototypeOf(value);
	return proto === null || Object.getPrototypeOf(proto) === null;
}

export interface ValueCheck {
	/**
	 * What `text` becomes in `field`, or in the list of that name; `undefined` leaves it out. Each
	 * value of a map or list of pictures is asked for as `pictureUrl`, whatever its key.
	 */
	readonly text: (field: string, text: string) => string | undefined;
	/** Whether a number may stand in `field`, or in the list of that name. Default: every one may. */
	readonly number?: (field: string, value: number) => boolean;
	/** Told the name of each field that was left out. */
	readonly refuse?: (field: string) => void;
	/** The fields of the outermost record that are checked elsewhere. */
	readonly skip?: ReadonlySet<string>;
	/** Keep an object that is not plain data (bytes, a date) as it is, instead of leaving it out. */
	readonly keepsInstances?: boolean;
}

interface Walk {
	readonly check: ValueCheck;
	/** What each object became, `undefined` while it is read; one read by its field, by that too. */
	readonly records: Map<object, unknown>;
	readonly byField: Map<string, Map<object, unknown>>;
	left: number;
}

/** A chart's workbook, whose bytes are written one number to a key. Only its reader opens it. */
const isWorkbookBytes = (field: string, value: object): boolean =>
	field === 'embeddedWorkbookData' && typeof (value as { 0?: unknown })[0] === 'number';

function checkedList(field: string, list: unknown[], walk: Walk, depth: number): unknown[] {
	let copy: unknown[] | undefined;
	for (let index = 0; index < list.length; index++) {
		const item = list[index];
		const next = checked(field, item, walk, depth);
		// A refused entry keeps its place: the lists beside it are read by the same index.
		if (!Object.is(next, item))
			(copy ??= [...list])[index] = next ?? (typeof item === 'number' ? 0 : '');
	}
	return copy ?? list;
}

function checkedRecord(
	record: Record<string, unknown>,
	walk: Walk,
	depth: number,
	skip?: ReadonlySet<string>,
	isMap = false,
): Record<string, unknown> {
	let copy: Record<string, unknown> | undefined;
	for (const field of Object.keys(record)) {
		if (skip?.has(field) || (!isMap && RAW_FIELD.test(field))) continue;
		const value = record[field];
		let next: unknown;
		// One that would change what the record inherits once it is copied is never kept.
		if (field === '__proto__') walk.check.refuse?.(field);
		else if (!isMap) next = checked(field, value, walk, depth);
		else if (typeof value === 'string') next = checked(PICTURE_MAP_ENTRY, value, walk, depth);
		else if (value !== undefined) walk.check.refuse?.(PICTURE_MAP_ENTRY);
		if (Object.is(next, value)) continue;
		copy ??= { ...record };
		if (next === undefined) delete copy[field];
		else copy[field] = next;
	}
	return copy ?? record;
}

function checkedObject(field: string, value: object, walk: Walk, depth: number): unknown {
	const isList = Array.isArray(value);
	const isMap = isPictureMap(field);
	let known = walk.records;
	if (isList || isMap) {
		known = walk.byField.get(field) ?? new Map<object, unknown>();
		walk.byField.set(field, known);
	}
	if (known.has(value)) return known.get(value);
	if (depth > MAX_VALUE_DEPTH) return undefined;
	known.set(value, undefined);
	let next: unknown;
	if (isList) next = checkedList(isMap ? PICTURE_MAP_ENTRY : field, value, walk, depth + 1);
	else if (isPlainRecord(value)) next = checkedRecord(value, walk, depth + 1, undefined, isMap);
	else if (walk.check.keepsInstances) next = value;
	known.set(value, next);
	return next;
}

function checked(field: string, value: unknown, walk: Walk, depth: number): unknown {
	if (typeof value === 'number') {
		if (walk.check.number?.(field, value) !== false) return value;
		walk.check.refuse?.(field);
		return undefined;
	}
	const isText = typeof value === 'string';
	if (!isText && (typeof value !== 'object' || value === null)) return value;
	let next: unknown;
	if (--walk.left >= 0) {
		if (isText) next = walk.check.text(field, value);
		else if (isWorkbookBytes(field, value)) next = value;
		else next = checkedObject(field, value, walk, depth);
	}
	if (next === undefined) walk.check.refuse?.(field);
	return next;
}

/**
 * `record` (or a list of records) without what `check` does not allow, or `record` itself when it
 * allows all of it. Only the objects around a value that is left out are copied. Each object is
 * read once.
 */
export function checkedValues<T extends object>(record: T, check: ValueCheck): T {
	const walk: Walk = {
		check,
		// A value that holds the outermost one again is left out as well.
		records: new Map([[record as object, undefined]]),
		byField: new Map(),
		left: MAX_VALUES,
	};
	const next = Array.isArray(record)
		? checkedList('', record, walk, 0)
		: checkedRecord(record as Record<string, unknown>, walk, 0, check.skip);
	return next as T;
}
