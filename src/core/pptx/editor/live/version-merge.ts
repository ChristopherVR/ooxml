/**
 * What others changed, applied to a state of the editor: where that state cannot take it, they win,
 * for that shape or that field alone. Everything else of the state is kept.
 *
 * @module editor/live/version-merge
 */
import { deepEqual } from '../../../opc/model-equality';
import { rebaseField } from '../render/collaboration-rebase';

type Rec = Record<string, unknown>;
type Item = Rec & { readonly id: string };

const isRecord = (value: unknown): value is Rec =>
	typeof value === 'object' && value !== null && !Array.isArray(value);
const isItemList = (value: unknown): value is Item[] =>
	Array.isArray(value) && value.every((item) => isRecord(item) && typeof item['id'] === 'string');
const isGroup = (value: Rec): boolean => value['type'] === 'group' && isItemList(value['children']);

const tryMerge = (key: string, before: unknown, next: unknown, room: unknown) =>
	rebaseField(key, before, next, room, 'matched');

/** Whether an item is in two places, as when one version has it in a group and another has not. */
function hasRepeated(items: readonly Item[], seen: Set<string> = new Set()): boolean {
	return items.some((item) => {
		if (seen.has(item.id)) return true;
		seen.add(item.id);
		return isGroup(item) && hasRepeated(item['children'] as Item[], seen);
	});
}

/** `room` where each item that cannot take what others changed is as it was `before` that. */
function settleItems(before: Item[], next: Item[], room: Item[]): Item[] {
	const [was, now, own] = [before, next, room].map(
		(list) => new Map(list.map((item) => [item.id, item])),
	);
	const result = room.map((item) => {
		const [old, current] = [was!.get(item.id), now!.get(item.id)];
		if (!old || !current) return item;
		if (![old, current, item].every(isGroup)) return settle('', old, current, item) as Item;
		const children = settle('children', old['children'], current['children'], item['children']);
		return settle('', old, current, { ...item, children }) as Item;
	});
	// An undo that takes an item out leaves it when others have worked on it since.
	let previous: string | undefined;
	for (const item of before) {
		if (!own!.has(item.id)) {
			const current = now!.get(item.id);
			if (!current || deepEqual(item, current)) continue;
			const at = previous === undefined ? -1 : result.findIndex(({ id }) => id === previous);
			result.splice(at + 1, 0, item);
		}
		previous = item.id;
	}
	return result;
}

/** `room`, or as much of it as takes what others changed. */
function settle(key: string, before: unknown, next: unknown, room: unknown): unknown {
	if (tryMerge(key, before, next, room)) return room;
	if (!isItemList(before) || !isItemList(next) || !isItemList(room)) return before;
	const settled = settleItems(before, next, room);
	return !hasRepeated(settled) && tryMerge(key, before, next, settled) ? settled : before;
}

/** `room` with what `next` changed since `before`. */
export function mergeVersion<T>(key: string, before: T, next: T, room: T): T {
	if (deepEqual(before, next)) return room;
	try {
		const merged =
			tryMerge(key, before, next, room) ??
			tryMerge(key, before, next, settle(key, before, next, room));
		return merged ? (merged.value as T) : next;
	} catch {
		// Nested too deep, say. The file is what everybody sees.
		return next;
	}
}

/** {@link mergeVersion} for the fields of a slide, each on its own where they do not go together. */
export function mergeFields<T extends object>(before: T, next: T, room: T): T {
	if (deepEqual(before, next)) return room;
	try {
		const whole = tryMerge('', before, next, room);
		if (whole) return whole.value as T;
		const [was, now, own] = [before, next, room] as [Rec, Rec, Rec];
		const settled: Rec = { ...own };
		for (const key of new Set([was, now, own].flatMap((fields) => Object.keys(fields))))
			settled[key] = settle(key, was[key], now[key], own[key]);
		return mergeVersion('', before, next, settled as T);
	} catch {
		return next;
	}
}
