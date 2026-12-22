/**
 * collaboration-history-restore.ts: a slide or shape that an undo brings back has everything it
 * had.
 *
 * Yjs restores a deleted map without the fields somebody else wrote at the moment it was deleted:
 * theirs came later and went with the old map, and the ones before them stay deleted. A table that
 * one person deleted while another typed in it came back with no table at all. So each step
 * remembers what the maps it deleted held, and an undo or redo fills in what is missing. Only those
 * maps are looked at, so an edit costs the same in a large deck.
 */
import type { AbstractType, Item, UndoManager, YEvent } from 'yjs';

import { awaitedValues } from '../collaboration-reconcile';
import type { YArrayLike, YDocLike, YMapLike } from '../collaboration-sync';

type StackItem = UndoManager['undoStack'][number];
type SharedType = AbstractType<unknown>;
type Values = ReadonlyMap<string, unknown>;
/** What the undo manager says about a step: the events of the change, by the list they are in. */
export interface StepEvent {
	stackItem: StackItem;
	changedParentTypes: ReadonlyMap<unknown, readonly YEvent<SharedType>[]>;
}

/** The lists of shapes of a slide. */
const LISTS = ['elements', 'notesShapes'];
/** The map or list that `item` put into its parent. */
const typeIn = (item: Item | null | undefined): SharedType | undefined =>
	(item?.content as { type?: SharedType } | undefined)?.type;
/** The id of a map, also of a deleted one: it never changes. */
const idOf = (map: SharedType): unknown => map._map.get('id')?.content.getContent().at(-1);

/** The slides and shapes that a change put into the deck or took out, each with a name for it. */
function* mapsIn(
	slides: unknown,
	{ changedParentTypes }: StepEvent,
	kind: 'added' | 'deleted',
): Generator<[name: string, map: SharedType]> {
	for (const event of changedParentTypes.get(slides) ?? []) {
		const { target } = event;
		if (!('toArray' in target)) {
			continue;
		}
		const isDeck = (target as unknown) === slides;
		for (const item of event.changes[kind]) {
			const map = typeIn(item);
			if (!map) {
				continue;
			}
			if (!isDeck) {
				const slide = target.parent as SharedType;
				yield [JSON.stringify([idOf(slide), target._item?.parentSub, idOf(map)]), map];
				continue;
			}
			yield [JSON.stringify([idOf(map)]), map];
			for (const list of LISTS) {
				let child = typeIn(map._map.get(list))?._start ?? null;
				for (; child; child = child.right) {
					const shape = typeIn(child);
					if (shape && (kind === 'added' ? !child.deleted : event.deletes(child))) {
						yield [JSON.stringify([idOf(map), list, idOf(shape)]), shape];
					}
				}
			}
		}
	}
}

/** Whether `item` is in one of the two sets of a step. */
const isIn = (set: StackItem['deletions'], { id }: Item): boolean =>
	(set.clients.get(id.client) ?? []).some(
		({ clock, len }) => clock <= id.clock && id.clock < clock + len,
	);

/**
 * The fields a deleted map had when its step began, of what Yjs keeps for the undo: not what the
 * step itself wrote first. Not its text or its shapes, which Yjs restores by their own parts.
 */
function valuesBefore(step: StackItem, map: SharedType, ydoc: YDocLike): Values {
	const values = awaitedValues(ydoc, map as unknown as YMapLike);
	map._map.forEach((last, key) => {
		let item: Item | null = last;
		while (item && isIn(step.insertions, item)) {
			item = item.left;
		}
		if (item && isIn(step.deletions, item) && !typeIn(item)) {
			values.set(key, item.content.getContent().at(-1));
		}
	});
	return values;
}

export interface DeletedValues {
	/** Remember what a change deleted, in its step. */
	record: (event: StepEvent) => void;
	/** The maps that an undo or redo, whose event this is, brought back, with their names. */
	restored: (event: StepEvent) => [name: string, map: YMapLike][];
	/** Give the maps that undoing `item` brought back the fields they lack. */
	fill: (item: StackItem, restored: readonly [name: string, map: YMapLike][]) => void;
}

export function createDeletedValues(ydoc: YDocLike, slides: YArrayLike): DeletedValues {
	const key = Symbol('deleted-values');
	const deletedIn = (item: StackItem) => item.meta.get(key) as Map<string, Values> | undefined;
	return {
		record(event) {
			const { stackItem } = event;
			const deleted = new Map(deletedIn(stackItem));
			for (const [name, map] of mapsIn(slides, event, 'deleted')) {
				// Of a step with several changes, the undo goes back to before the first.
				if (!deleted.has(name)) {
					deleted.set(name, valuesBefore(stackItem, map, ydoc));
				}
			}
			if (deleted.size > 0) {
				stackItem.meta.set(key, deleted);
			}
		},
		restored: (event) =>
			[...mapsIn(slides, event, 'added')].map(([name, map]) => [name, map as unknown as YMapLike]),
		fill(item, restored) {
			const deleted = deletedIn(item);
			for (const [name, map] of deleted ? restored : []) {
				deleted?.get(name)?.forEach((value, field) => {
					if (map.get(field) === undefined) {
						map.set(field, value);
					}
				});
			}
		},
	};
}
