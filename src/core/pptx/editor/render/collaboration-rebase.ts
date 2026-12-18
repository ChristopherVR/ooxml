/**
 * collaboration-rebase.ts: carry one person's unpublished edits over to newer room content.
 *
 * A change from the room used to replace the slides an editor shows, so an edit that had not been
 * written to the room yet (made during a dropped connection, or not rendered yet) was lost; and an
 * editor that kept showing older slides wrote them over the collaborator's change. Both are the
 * same three-way question: what did this person change since the slides they last shared
 * (`base`)? `rebaseSlides` applies exactly that to the slides the room holds now.
 *
 * - Slides and elements are matched by `id`, and their fields merge one by one. Plain objects and
 *   lists of items with ids inside a field merge the same way.
 * - The same field changed by both: the local value is kept (it is the later write).
 * - A slide or element the room no longer has stays deleted.
 * - Only what this person moved changes place.
 * - Text edits merge by character, so both people's typing survives.
 */

import { longestIncreasing } from '../../../geometry/longest-increasing';
import { deepEqual } from '../../../opc/model-equality';
import type { PptxSlide, TextSegment } from '../../index';
import { rebaseTextSegments } from './collaboration-rebase-text';
import { inlineListBodyText } from './inline-list-body';

type Rec = Record<string, unknown>;
type Item = Rec & { id: string };

const isRecord = (value: unknown): value is Rec =>
	typeof value === 'object' && value !== null && !Array.isArray(value);

/** A list whose items all have an id of their own, which is what lets them be matched. */
function isKeyedList(value: unknown): value is Item[] {
	return (
		Array.isArray(value) &&
		value.every((item) => isRecord(item) && typeof item.id === 'string') &&
		new Set(value.map((item: Item) => item.id)).size === value.length
	);
}

const byId = (items: readonly Item[]): Map<string, Item> =>
	new Map(items.map((item) => [item.id, item]));

/** Ids both lists hold whose order relative to the others changed between them. */
function movedIds(base: readonly Item[], local: readonly Item[]): Set<string> {
	const before = new Map(base.map((item, index) => [item.id, index]));
	const common = local.filter((item) => before.has(item.id));
	const stayed = longestIncreasing(common.map((item) => before.get(item.id) ?? -1));
	return new Set(common.filter((_item, index) => !stayed.has(index)).map((item) => item.id));
}

function rebaseList(base: readonly Item[], local: readonly Item[], room: readonly Item[]): Item[] {
	const before = byId(base);
	const mine = byId(local);
	const theirs = byId(room);
	const moved = movedIds(base, local);
	const merged = (item: Item): Item => {
		const own = mine.get(item.id);
		const old = before.get(item.id);
		return own ? (old ? (rebaseRecord(old, own, item) as Item) : own) : item;
	};
	const result = room
		.filter((item) => !moved.has(item.id) && (mine.has(item.id) || !before.has(item.id)))
		.map(merged);
	// Added and moved items follow the item they follow locally.
	let previous: string | undefined;
	for (const item of local) {
		const current = theirs.get(item.id);
		const added = !current && !before.has(item.id);
		if (added || (current && moved.has(item.id))) {
			const after = previous;
			const at = after === undefined ? 0 : result.findIndex((entry) => entry.id === after) + 1;
			result.splice(at, 0, current ? merged(current) : item);
		}
		if (added || current) {
			previous = item.id;
		}
	}
	return result;
}

function rebaseValue(key: string, base: unknown, local: unknown, room: unknown): unknown {
	if (deepEqual(local, base) || deepEqual(local, room)) {
		return room;
	}
	if (deepEqual(room, base)) {
		return local;
	}
	if (key === 'textSegments' && [base, local, room].every(Array.isArray)) {
		return rebaseTextSegments(base as TextSegment[], local as TextSegment[], room as TextSegment[]);
	}
	// Source XML is only valid as a whole.
	if (/xml$/iu.test(key)) {
		return local;
	}
	if (isKeyedList(base) && isKeyedList(local) && isKeyedList(room)) {
		return rebaseList(base, local, room);
	}
	return isRecord(base) && isRecord(local) && isRecord(room)
		? rebaseRecord(base, local, room)
		: local;
}

function rebaseRecord(base: Rec, local: Rec, room: Rec): Rec {
	const result: Rec = { ...room };
	let changed = false;
	for (const key of new Set([...Object.keys(base), ...Object.keys(local)])) {
		const value = rebaseValue(key, base[key], local[key], room[key]);
		if (value === room[key]) {
			continue;
		}
		changed = true;
		if (value === undefined) {
			delete result[key];
		} else {
			result[key] = value;
		}
	}
	if (!changed) {
		return room;
	}
	// The plain text mirrors the runs, which may now hold both people's typing.
	if (Array.isArray(result.textSegments) && result.textSegments.length > 0) {
		result.text = inlineListBodyText(result.textSegments as TextSegment[]);
	}
	return result;
}

/**
 * `room` with the changes `local` made since `base`. Returns `room` itself when there are none.
 * Slides without an id cannot be matched: `room` is then returned as it is.
 */
export function rebaseSlides(
	base: readonly PptxSlide[],
	local: readonly PptxSlide[],
	room: PptxSlide[],
): PptxSlide[] {
	const lists: unknown[] = [base, local, room];
	if (deepEqual(base, local) || !lists.every(isKeyedList)) {
		return room;
	}
	return rebaseList(
		lists[0] as Item[],
		lists[1] as Item[],
		lists[2] as Item[],
	) as unknown as PptxSlide[];
}

/**
 * The slides an editor shows after the room changed: the room's, with the edits this person has not
 * published yet. `lastShared` is the JSON of the slides the editor last took from or wrote to the
 * room (the echo baseline every binding keeps), empty when it shared none, which takes the room's
 * slides alone.
 */
export function adoptRoomSlides(
	lastShared: string,
	local: readonly PptxSlide[],
	room: PptxSlide[],
): PptxSlide[] {
	if (lastShared === '' || JSON.stringify(local) === lastShared) {
		return room;
	}
	return rebaseSlides(JSON.parse(lastShared) as PptxSlide[], local, room);
}
