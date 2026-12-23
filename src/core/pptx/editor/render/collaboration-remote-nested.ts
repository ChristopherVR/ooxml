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

const RESOURCE_FIELD = /(?:path|data|url|image|src)$/iu;
const PAINT_FIELD =
	/(?:colou?rs?|gradient|gradient(?:fill)?css|background|foreground|^fill|^stroke)$/iu;

/** XML kept as the file had it, which no surface paints from. */
const RAW_FIELD = /^@_|:|xml$|^rawTiming$/iu;

/** Deeper than any structure of the model, and shallow enough for every engine's call stack. */
const MAX_DEPTH = 200;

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

function checked(
	field: string,
	value: unknown,
	refuse: (field: string) => void,
	media: CollaborationMedia | undefined,
	depth: number,
): unknown {
	if (typeof value === 'string') {
		if (isAllowed(field, value, media)) return value;
		refuse(field);
		return undefined;
	}
	if (typeof value !== 'object' || value === null) return value;
	if (depth > MAX_DEPTH) {
		refuse(field);
		return undefined;
	}
	if (Array.isArray(value)) {
		let copy: unknown[] | undefined;
		value.forEach((item: unknown, index) => {
			const next = checked(field, item, refuse, media, depth + 1);
			// A refused entry keeps its place: the lists beside it are read by the same index.
			if (next !== item) (copy ??= [...(value as unknown[])])[index] = next ?? '';
		});
		return copy ?? value;
	}
	return checkedRecord(value as Record<string, unknown>, refuse, media, depth + 1);
}

function checkedRecord(
	record: Record<string, unknown>,
	refuse: (field: string) => void,
	media: CollaborationMedia | undefined,
	depth: number,
): Record<string, unknown> {
	let copy: Record<string, unknown> | undefined;
	for (const [field, value] of Object.entries(record)) {
		if (RAW_FIELD.test(field)) continue;
		const next = checked(field, value, refuse, media, depth);
		if (next === value) continue;
		copy ??= { ...record };
		if (next === undefined) delete copy[field];
		else copy[field] = next;
	}
	return copy ?? record;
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
	const refuseOnce = (field: string): void => {
		if (!told.has(field)) refuse(field);
		told.add(field);
	};
	for (const [field, value] of Object.entries(record)) {
		if (skip.has(field) || RAW_FIELD.test(field)) continue;
		const next = checked(field, value, refuseOnce, media, 0);
		if (next === value) continue;
		if (next === undefined) delete record[field];
		else record[field] = next;
	}
}
