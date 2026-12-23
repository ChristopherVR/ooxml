/**
 * collaboration-remote-nested.ts: the resources and paints inside the structures a peer sends
 * (a table's cells, a shape's fill, a run's bullet, a chart's series).
 *
 * `collaboration-remote-values.ts` knows the rule of each top-level resource field. Below that a
 * value is recognised by the role its field's name states, as `linked-content.ts` does, so a field
 * added to the model later is checked from the day it is shared: a `...Path`/`...Data`/`...Url`/
 * `...Image`/`...Src` that holds inline data must hold a well-formed `data:` URL, and a colour or
 * gradient must be one (`cssPaint`). Linked addresses pass: each viewer decides about them where it
 * draws.
 */
import { cssPaint } from '../../../color/css-paint';
import { isAllowedResourceUrl, parseDataUrlHeader } from '../../../opc/safe-resource-url';
import type { CollaborationMedia } from './collaboration-media';
import { isPlainRecord, MAX_VALUE_DEPTH } from './collaboration-plain-value';

const RESOURCE_FIELD = /(?:path|data|url|image|src)$/iu;
const PAINT_FIELD =
	/(?:colou?rs?|gradient|gradient(?:fill)?css|background|foreground|^fill|^stroke)$/iu;

/** XML kept as the file had it, which no surface paints from. */
const RAW_FIELD = /^@_|:|xml$|^rawTiming$/iu;

/** Texts and objects read in one element or slide: far above the largest chart or table. */
const MAX_VALUES = 5_000_000;

/** What ends an address early in the places an address is written into. */
const NOT_BASE64 = ['"', "'", '(', ')', '\\', '<'];

function isInlineResource(value: string, media: CollaborationMedia | undefined): boolean {
	if (media?.accepts(value, 'file') === true) return true;
	if (!isAllowedResourceUrl(value, { kind: 'file' })) return false;
	return !parseDataUrlHeader(value)?.base64 || !NOT_BASE64.some((mark) => value.includes(mark));
}

function isAllowed(field: string, value: string, media: CollaborationMedia | undefined): boolean {
	if (PAINT_FIELD.test(field)) return value === '' || cssPaint(value) !== undefined;
	return (
		!RESOURCE_FIELD.test(field) ||
		!/^\s*(?:data|blob):/iu.test(value) ||
		isInlineResource(value, media)
	);
}

/** One reading of an element or slide. */
interface Reading {
	readonly refuse: (field: string) => void;
	readonly media: CollaborationMedia | undefined;
	/** What each object became, `undefined` while it is read; a list by the field it is under. */
	readonly records: Map<object, unknown>;
	readonly lists: Map<string, Map<object, unknown>>;
	left: number;
}

/** A chart's workbook, whose bytes are written one number to a key. Only its reader opens it. */
const isWorkbookBytes = (field: string, value: object): boolean =>
	field === 'embeddedWorkbookData' && typeof (value as { 0?: unknown })[0] === 'number';

function checkedList(field: string, list: unknown[], reading: Reading, depth: number): unknown[] {
	let copy: unknown[] | undefined;
	for (let index = 0; index < list.length; index++) {
		const item = list[index];
		const next = checked(field, item, reading, depth);
		// A refused entry keeps its place: the lists beside it are read by the same index.
		if (next !== item) (copy ??= [...list])[index] = next ?? '';
	}
	return copy ?? list;
}

function checkedRecord(
	record: Record<string, unknown>,
	reading: Reading,
	depth: number,
): Record<string, unknown> {
	let copy: Record<string, unknown> | undefined;
	for (const field of Object.keys(record)) {
		if (RAW_FIELD.test(field)) continue;
		const value = record[field];
		const next = checkedField(field, value, reading, depth);
		if (next === value) continue;
		copy ??= { ...record };
		if (next === undefined) delete copy[field];
		else copy[field] = next;
	}
	return copy ?? record;
}

function checkedObject(field: string, value: object, reading: Reading, depth: number): unknown {
	const isList = Array.isArray(value);
	let known = reading.records;
	if (isList) {
		known = reading.lists.get(field) ?? new Map<object, unknown>();
		reading.lists.set(field, known);
	}
	if (known.has(value)) return known.get(value);
	if (depth > MAX_VALUE_DEPTH) return undefined;
	known.set(value, undefined);
	let next: unknown;
	if (isList) next = checkedList(field, value, reading, depth + 1);
	else if (isPlainRecord(value)) next = checkedRecord(value, reading, depth + 1);
	known.set(value, next);
	return next;
}

function checked(field: string, value: unknown, reading: Reading, depth: number): unknown {
	const isText = typeof value === 'string';
	if (!isText && (typeof value !== 'object' || value === null)) return value;
	let next: unknown;
	if (--reading.left >= 0) {
		if (!isText) {
			next = isWorkbookBytes(field, value) ? value : checkedObject(field, value, reading, depth);
		} else if (isAllowed(field, value, reading.media)) {
			next = value;
		}
	}
	if (next === undefined) reading.refuse(field);
	return next;
}

/** {@link checked}, for a field by its name: one that would change what the record is, is left out. */
function checkedField(field: string, value: unknown, reading: Reading, depth: number): unknown {
	if (field !== '__proto__') return checked(field, value, reading, depth);
	reading.refuse(field);
	return undefined;
}

/**
 * Leave out every nested resource and paint of `record` that is not allowed, in place at the top
 * level and on copies below it (what the room holds is never changed). `skip` names the fields
 * checked elsewhere; `refuse` is told each name of a field left out, once.
 */
export function dropInvalidNested(
	record: Record<string, unknown>,
	skip: ReadonlySet<string>,
	refuse: (field: string) => void,
	media?: CollaborationMedia,
): void {
	const told = new Set<string>();
	const reading: Reading = {
		refuse(field) {
			if (!told.has(field)) refuse(field);
			told.add(field);
		},
		media,
		records: new Map(),
		lists: new Map(),
		left: MAX_VALUES,
	};
	for (const field of Object.keys(record)) {
		if (skip.has(field) || RAW_FIELD.test(field)) continue;
		const value = record[field];
		const next = checkedField(field, value, reading, 0);
		if (next === value) continue;
		if (next === undefined) delete record[field];
		else record[field] = next;
	}
}
