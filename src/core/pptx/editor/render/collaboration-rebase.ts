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
 * - Text edits merge by word, so both people's typing survives. Of a word that both changed, the room's
 *   version stays, and the slide gets the warning below.
 * - A table or chart whose changes cannot be put together stays the room's, and its slide gets a
 *   `COLLABORATION_EDIT_DROPPED` warning, which the bindings show.
 * - Grouping and ungrouping: see collaboration-rebase-groups.ts.
 *
 * Room content is untrusted: a merge that fails (nesting too deep, say) gives the room's slides, so
 * a hostile change can cost this person's unpublished edits but never anyone's published ones.
 */

import { longestIncreasing } from '../../../geometry/longest-increasing';
import { deepEqual } from '../../../opc/model-equality';
import type { PptxCompatibilityWarning, PptxSlide, TextSegment } from '../../index';
import type { Carry, Item } from './collaboration-rebase-groups';
import { rebaseGroups } from './collaboration-rebase-groups';
import { rebaseGrid } from './collaboration-rebase-grid';
import { rebaseSequence } from './collaboration-rebase-sequence';
import { rebaseTextSegments } from './collaboration-rebase-text';
import { droppedEditWarning, REMOTE_EDIT_DROPPED } from './collaboration-remote-values';
import { takeInText } from './collaboration-shared-texts';
import { inlineListBodyText } from './inline-list-body';
import { segmentsToPlainText } from './notes-segments';

type Rec = Record<string, unknown>;

/**
 * Elements of the slide being merged of which something stayed the room's; undefined for its notes.
 */
let dropped: (string | undefined)[] = [];
let isConflict = false;
/** Rows and columns that cannot be told apart are taken by place (`matchByPlace`). */
let isPlaced = false;
/** Of a word both changed, which version stays; the other is told of in `dropped`. */
let isTextRooms = false;
let isTextLost = false;
/** An item `room` took out while `local` changed it is a conflict, and does not go. */
let isKept = false;
/** Tells one notice from the next for the same table (`createRemoteValueNotifier`). */
let notices = 0;

const isXml = (key: string): boolean => /xml$/iu.test(key);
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

function rebaseList(
	base: readonly Item[],
	local: readonly Item[],
	room: readonly Item[],
	carry: Carry = (item) => item,
): Item[] {
	const before = byId(base);
	const mine = byId(local);
	const theirs = byId(room);
	const moved = movedIds(base, local);
	const merged = (item: Item): Item => {
		const own = mine.get(item.id);
		const old = before.get(item.id);
		return own ? (old ? (rebaseRecord(old, own, item, carry) as Item) : own) : item;
	};
	// What an undo takes out has to be as it was.
	isConflict ||=
		isKept &&
		base.some((item) => {
			const own = theirs.has(item.id) ? undefined : mine.get(item.id);
			return own !== undefined && !deepEqual(own, item);
		});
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
			result.splice(at, 0, current ? merged(current) : carry(item));
		}
		if (added || current) {
			previous = item.id;
		}
	}
	return result;
}

/** A slide's elements, whose shapes may have gone into or out of groups. */
function rebaseElements(base: Item[], local: Item[], room: Item[]): Item[] {
	const groups = rebaseGroups(
		base,
		local,
		room,
		(old, own, item) => rebaseRecord(old, own, item) as Item,
	);
	return groups && 'items' in groups ? groups.items : rebaseList(base, local, room, groups?.carry);
}

function rebaseValue(
	key: string,
	base: unknown,
	local: unknown,
	room: unknown,
	carry?: Carry,
): unknown {
	if (deepEqual(local, base) || deepEqual(local, room)) {
		return room;
	}
	if (deepEqual(room, base)) {
		return local;
	}
	// Both gave the item something it did not have, such as its first comments.
	if (base === undefined && Array.isArray(local) && Array.isArray(room)) {
		base = [];
	} else if (base === undefined && isRecord(local) && isRecord(room)) {
		base = {};
	}
	if (
		(key === 'textSegments' || key === 'notesSegments') &&
		[base, local, room].every(Array.isArray)
	) {
		return rebaseTextSegments(
			base as TextSegment[],
			local as TextSegment[],
			room as TextSegment[],
			{
				wins: isTextRooms ? 'room' : 'local',
				isUndo: isKept,
				onLost: () => (isTextLost = true),
			},
		);
	}
	// Source XML is only valid as a whole.
	if (isXml(key)) {
		return local;
	}
	if (isKeyedList(base) && isKeyedList(local) && isKeyedList(room)) {
		return key === 'elements'
			? rebaseElements(base, local, room)
			: rebaseList(base, local, room, key === 'children' ? carry : undefined);
	}
	const merge = (old: unknown, own: unknown, item: unknown): unknown =>
		rebaseValue('', old, own, item);
	const grid = rebaseGrid(
		key,
		[base, local, room],
		merge,
		(old, own, item, lists) => rebaseRecord(old, own, item, undefined, lists),
		{ isPlaced, isKept },
	);
	if (grid === 'conflict') {
		isConflict = true;
		return room;
	}
	if (grid) {
		return grid;
	}
	if (Array.isArray(base) && Array.isArray(local) && Array.isArray(room)) {
		const { items, isTaken } = rebaseSequence(base, local, room, merge);
		isConflict ||= isKept && isTaken;
		return items;
	}
	return isRecord(base) && isRecord(local) && isRecord(room)
		? rebaseRecord(base, local, room)
		: local;
}

/** With `merged`, the fields it holds are merged already. */
function rebaseRecord(base: Rec, local: Rec, room: Rec, carry?: Carry, merged: Rec = {}): Rec {
	if (local === base && Object.keys(merged).length === 0) {
		return room;
	}
	const result: Rec = { ...room };
	const known = dropped.length;
	let [changed, hasConflict] = [false, false];
	for (const key of new Set([base, local, merged].flatMap((item) => Object.keys(item)))) {
		const value =
			key in merged ? merged[key] : rebaseValue(key, base[key], local[key], room[key], carry);
		if (isConflict) {
			isConflict = false;
			dropped.push(String(local.id));
			hasConflict = true;
		}
		if (isTextLost && isTextRooms) {
			isTextLost = false;
			dropped.push(Array.isArray(room.elements) ? undefined : String(local.id));
		}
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
	if (hasConflict) {
		// The source XML of the table goes with it.
		Object.keys(result).forEach((key) => isXml(key) && delete result[key]);
		Object.keys(room).forEach((key) => isXml(key) && (result[key] = room[key]));
	}
	if (Array.isArray(room.elements) && dropped.length > known) {
		changed = true;
		result.warnings = [
			...((result.warnings as PptxCompatibilityWarning[] | undefined) ?? []).filter(
				(item) => item.code !== REMOTE_EDIT_DROPPED,
			),
			...dropped
				.splice(known)
				.map((elementId) => droppedEditWarning(String(room.id), elementId, String(++notices))),
		];
	}
	if (!changed) {
		return room;
	}
	takeInText(result, result.textSegments ?? room.textSegments);
	// The plain text mirrors the runs, which may now hold both people's typing.
	if (Array.isArray(result.textSegments) && result.textSegments.length > 0) {
		result.text = inlineListBodyText(result.textSegments as TextSegment[]);
	}
	const notes = result.notesSegments;
	if (Array.isArray(notes) && notes !== local.notesSegments && notes !== room.notesSegments) {
		result.notes = segmentsToPlainText(notes as TextSegment[]);
	}
	return result;
}

/**
 * One field that two people changed at the same moment (collaboration-edits.ts), merged like the
 * unpublished edits above: where both changed the same, `local` stays. Undefined when it cannot be.
 * `undo`: `room` is the state an undo or redo goes to. It takes nothing out that somebody else changed
 * since. `byPlace`: in a table or chart that has the rows and columns it had, its cell is then the one
 * in that place. `isLost`: a word of `room` is not in the value, since `local` has another one there.
 */
export function rebaseField(
	key: string,
	base: unknown,
	local: unknown,
	room: unknown,
	undo?: 'matched' | 'byPlace',
): { value: unknown; isLost: boolean } | undefined {
	dropped = [];
	isConflict = false;
	isTextLost = false;
	isPlaced = undo === 'byPlace';
	isKept = undo !== undefined;
	try {
		const value = rebaseValue(key, base, local, room);
		return !isConflict && dropped.length === 0 ? { value, isLost: isTextLost } : undefined;
	} finally {
		dropped = [];
		isConflict = false;
		isPlaced = false;
		isKept = false;
		isTextLost = false;
	}
}

/**
 * `room` with the changes `local` made since `base`. Returns `room` itself when there are none, when
 * slides have no id to match them by, and when the merge fails.
 */
export function rebaseSlides(
	base: readonly PptxSlide[],
	local: readonly PptxSlide[],
	room: PptxSlide[],
): PptxSlide[] {
	const lists: unknown[] = [base, local, room];
	dropped = [];
	isConflict = false;
	isTextLost = false;
	isTextRooms = true;
	try {
		if (deepEqual(base, local) || !lists.every(isKeyedList)) {
			return room;
		}
		return rebaseList(
			lists[0] as Item[],
			lists[1] as Item[],
			lists[2] as Item[],
		) as unknown as PptxSlide[];
	} catch {
		return room;
	} finally {
		isTextRooms = false;
	}
}
