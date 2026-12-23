/**
 * collaboration-kept-values.ts: when a write leaves a value of the room as it is.
 *
 * A reader leaves out each value it does not accept (collaboration-remote-values.ts). The slides of
 * this page then lack something that the room holds, and writing them as they are would remove it
 * for everybody, also for a later version that knows the value. So a field of which this page
 * still has what it was shown is not written. One that was changed here, and an item that is
 * written anew at another place, are written as this page has them: nothing is ever put back
 * into a value of this page.
 *
 * A field that was shown without an address is written all the same, so that no participant with
 * an older version loads it.
 *
 * Nothing has to be remembered for that: what was shown follows from what the room holds. Values
 * are compared as the room has them, with a token for each picture of the room.
 */

import { deepEqual } from '../../../opc/model-equality';
import { safeIdToken } from '../../../opc/part-name';
import { withGeometryInRange } from '../../core/utils/number-ranges';
import { type EditPlace, isLoggedKey, type RoomEdits } from './collaboration-edits';
import { mediaTokenId } from './collaboration-media-token';
import { isPlainValue } from './collaboration-plain-value';
import { dropInvalidNested, type MediaCheck, takeFields } from './collaboration-remote-nested';
import { sanitizeRemoteElements } from './collaboration-remote-values';
import type { YMapLike } from './collaboration-sync';
import { decodeDelta, encodeSegmentsToDelta } from './collaboration-text-codec';

type Fields = Record<string, unknown>;

/** The pictures of the room, which a reader accepts by what their bytes are. */
const TOKENS: MediaCheck = { accepts: (value) => mediaTokenId(value) !== undefined };

/** A scheme, a host, a CSS escape, or a CSS function that loads what it names. */
const NAMES_ADDRESS = /[:\\]|\/\/|(?:url|src|image|image-set)\(/iu;

/** The shapes of a group with the ids this page knows them by, and nothing else left out. */
function withSafeIds(shapes: unknown): unknown[] {
	const list: unknown[] = Array.isArray(shapes) ? shapes : [];
	return list.flatMap((shape) => {
		const { id, children } = (shape ?? {}) as Fields;
		if (typeof id !== 'string' || id === '') return [];
		const safe = { ...(shape as Fields), id: safeIdToken(id) };
		return [children === undefined ? safe : { ...safe, children: withSafeIds(children) }];
	});
}

/** `room` as this page shows it; the same value when it shows all of it. */
function shownOf(field: string, room: unknown, elsewhere: ReadonlySet<string>): unknown {
	if (field === 'children') return sanitizeRemoteElements(withSafeIds(room), [], TOKENS);
	if (!isPlainValue(room)) return undefined;
	const record: Fields = { [field]: room };
	takeFields(record, withGeometryInRange(record));
	dropInvalidNested(record, elsewhere, () => undefined, TOKENS);
	return record[field];
}

/** Whether two values of `field` are one. A shared text joins the runs that look the same. */
function isSame(field: string, a: unknown, b: unknown): boolean {
	if (deepEqual(a, b)) return true;
	if (field !== 'textSegments' || !Array.isArray(a) || !Array.isArray(b)) return false;
	const [left, right] = [a, b].map((runs: unknown[]) => decodeDelta(encodeSegmentsToDelta(runs)));
	return deepEqual(left, right);
}

/** Whether a text of `room` that is not in `shown` names an address. */
function hidesAddress(room: unknown, shown: unknown): boolean {
	if (room === shown) return false;
	if (typeof room === 'string') return NAMES_ADDRESS.test(room);
	if (typeof room !== 'object' || room === null) return false;
	const known = (typeof shown === 'object' && shown !== null ? shown : {}) as Fields;
	return Object.entries(room).some(([key, value]) =>
		hidesAddress(value, Object.hasOwn(known, key) ? known[key] : undefined),
	);
}

/**
 * Whether `field`, of which the room holds `room` and this page has `next`, is not to be written:
 * a part of it was not shown, the rest is as it was shown, and that part names no address.
 * `elsewhere` names the fields whose own rules a write follows.
 */
export function isLeftAlone(
	field: string,
	room: unknown,
	next: unknown,
	elsewhere: ReadonlySet<string>,
): boolean {
	const isGroup = field === 'children';
	if (!isGroup && elsewhere.has(field)) return false;
	try {
		const held = isGroup ? withSafeIds(room) : room;
		const shown = shownOf(field, held, elsewhere);
		return shown !== held && isSame(field, shown, next) && !hidesAddress(held, shown);
	} catch {
		// Nested too deep to compare.
		return false;
	}
}

/** What a write of `next` leaves in a field that the room holds as JSON text. */
export function keptText(
	field: string,
	room: unknown,
	next: string | undefined,
	elsewhere: ReadonlySet<string>,
): string | undefined {
	if (typeof room !== 'string' || room === '' || room === next) return next;
	try {
		const own: unknown = next === undefined ? undefined : JSON.parse(next);
		return isLeftAlone(field, JSON.parse(room), own, elsewhere) ? room : next;
	} catch {
		// Not a text that a reader could take.
		return next;
	}
}

/** The JSON text the room holds under `key`, with the changes made to it at the same moment. */
export const roomTextOf = (
	ymap: YMapLike,
	key: string,
	place: EditPlace,
	edits: RoomEdits | undefined,
): unknown => (edits && isLoggedKey(key) ? edits.read(ymap, place, key, []) : ymap.get(key));
