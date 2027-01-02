// The order in which the drawings of a sheet lie on each other. Each kind of drawing is a list of
// its own, which orders its items among themselves only, so `xlsx:stack` has one number per drawing
// for all of them. A room without numbers for a sheet (nobody of this build changed its drawings)
// says nothing of the order, and an older build that brings one picture before another changes the
// list of pictures only: among the drawings of one kind that list decides.
import type { DrawingObject, Worksheet } from '../model';
import type { KeyedStore, PartIds, PrefixStore } from '../collab/keyed';
import type { XlsxPresence } from '../collab/presence';
import { isRecord } from './checks';
import { drawnListOf, type DrawnList } from './drawn';

export interface StackHost {
	/** The numbers of one sheet. */
	stack: PrefixStore;
	store: (part: DrawnList) => KeyedStore;
	ids: (part: DrawnList) => PartIds;
	/** New numbers that put a sequence of them in order (`collab/sheets.ts`). */
	reorder: (current: readonly (number | undefined)[]) => Map<number, number>;
}

/** Whether the room has this drawing. */
const isInRoom = (drawing: DrawingObject, ids: StackHost['ids']): boolean => {
	const list = drawnListOf(drawing);
	return list !== undefined && ids(list).byItem.has(drawing);
};

/** Whether no drawing is lost to somebody when these are grouped, or this group is taken apart. */
export const canGroup = (
	drawings: readonly (DrawingObject | undefined)[],
	peers: readonly Pick<XlsxPresence, 'joined' | 'groups'>[],
	ids: StackHost['ids'],
): boolean =>
	peers.every((peer) => peer.joined === undefined || peer.groups) &&
	drawings.every(
		(drawing) =>
			!!drawing &&
			((drawing.kind === 'unsupported' && drawing.shape?.kind === 'group') ||
				isInRoom(drawing, ids)),
	);

interface Placed {
	drawing: DrawingObject;
	list: DrawnList;
	id: string;
	/** The place in its own list. */
	i: number;
}

/** The drawings of `sheet` that the room has. */
function placed(sheet: Worksheet, host: StackHost): Placed[] {
	const known = new Map<DrawnList, Map<string, unknown>>();
	return sheet.drawings.flatMap((drawing) => {
		const list = drawnListOf(drawing);
		const key = list && host.ids(list).byItem.get(drawing);
		if (list === undefined || key === undefined) return [];
		let entries = known.get(list);
		if (!entries) known.set(list, (entries = new Map(host.store(list).entries())));
		const entry = entries.get(key);
		return isRecord(entry) && typeof entry.i === 'number'
			? [{ drawing, list, id: `${list}:${key}`, i: entry.i }]
			: [];
	});
}

const numberOf = (raw: unknown): number | undefined =>
	typeof raw === 'number' && Number.isFinite(raw) ? raw : undefined;

/**
 * Numbers the drawings of `sheet` as they lie, changing as few numbers as that takes. The number of
 * a deleted drawing stays: whoever deleted it may take that back after someone else's edit.
 */
export function writeStack(sheet: Worksheet, host: StackHost): void {
	const { stack, reorder } = host;
	const items = placed(sheet, host);
	for (const [at, value] of reorder(items.map(({ id }) => numberOf(stack.get(id)))))
		stack.setIfChanged(items[at]!.id, value);
}

/** Puts the drawings the room has in its order; the others keep their places. */
export function applyStack(sheet: Worksheet, host: StackHost): boolean {
	const { stack } = host;
	const items = placed(sheet, host);
	if (items.length < 2 || !stack.keys().length) return false;
	const byId = (a: Placed, b: Placed): number => (a.id < b.id ? -1 : 1);
	const sorted = items
		.map((item) => ({ ...item, z: numberOf(stack.get(item.id)) ?? Infinity }))
		.sort((a, b) => (a.z === b.z ? byId(a, b) : a.z - b.z));
	const lists = new Map<DrawnList, Placed[]>();
	for (const item of items) {
		const list = lists.get(item.list);
		if (list) list.push(item);
		else lists.set(item.list, [item]);
	}
	for (const list of lists.values()) list.sort((a, b) => a.i - b.i || byId(a, b)).reverse();
	const next = sorted.map(({ list }) => lists.get(list)!.pop()!.drawing);
	const mine = new Set(next);
	let k = 0;
	let changed = false;
	sheet.drawings.forEach((drawing, at) => {
		if (!mine.has(drawing)) return;
		const other = next[k++]!;
		if (other === drawing) return;
		sheet.drawings[at] = other;
		changed = true;
	});
	return changed;
}
