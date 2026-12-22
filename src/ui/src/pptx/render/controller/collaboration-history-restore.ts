/**
 * collaboration-history-restore.ts: a slide or shape that an undo brings back has everything it
 * had.
 *
 * Yjs restores a deleted map without the fields somebody else wrote at the moment it was deleted:
 * theirs came later and went with the old map, and the ones before them stay deleted. A table that
 * one person deleted while another typed in it came back with no table at all. So each step
 * remembers what the maps it deleted held, and an undo or redo fills in what is missing.
 */
import type { UndoManager } from 'yjs';

import { awaitedValues } from '../collaboration-reconcile';
import type { YArrayLike, YDocLike, YMapLike } from '../collaboration-sync';

type StackItem = UndoManager['undoStack'][number];
type Values = ReadonlyMap<string, unknown>;

const entriesOf = (list: unknown): YMapLike[] =>
	((list as YArrayLike | undefined)?.toArray?.() ?? []).filter(
		(item): item is YMapLike => typeof (item as Partial<YMapLike> | null)?.get === 'function',
	);

/** Every slide and shape, copies included, with a name for it. */
function forEachMap(slides: YArrayLike, visit: (map: YMapLike, name: string) => void): void {
	for (const slide of entriesOf(slides)) {
		const slideId = slide.get('id');
		visit(slide, JSON.stringify([slideId]));
		for (const element of entriesOf(slide.get('elements'))) {
			visit(element, JSON.stringify([slideId, element.get('id')]));
		}
	}
}

/** The fields of a map; not its text or its shapes, which Yjs restores by their own parts. */
function valuesOf(ydoc: YDocLike, map: YMapLike): Values {
	const values = awaitedValues(ydoc, map);
	map.forEach((value: unknown, key: string) => {
		if (typeof (value as { observe?: unknown } | null)?.observe !== 'function') {
			values.set(key, value);
		}
	});
	return values;
}

export interface DeletedValues {
	/** Before a change of this page: what everything holds. */
	hold: () => void;
	/** The change is in `item`: remember what it deleted. */
	record: (item: StackItem) => void;
	/** After the change. */
	release: () => void;
	/** The maps there are, for `fill` after an undo. */
	present: () => ReadonlySet<YMapLike>;
	/** Give the maps that undoing `item` brought back the fields they lack. */
	fill: (item: StackItem, before: ReadonlySet<YMapLike>) => void;
}

export function createDeletedValues(ydoc: YDocLike, slides: YArrayLike): DeletedValues {
	const key = Symbol('deleted-values');
	let held: Map<YMapLike, { name: string; values: Values }> | undefined;
	const present = (): Set<YMapLike> => {
		const maps = new Set<YMapLike>();
		forEachMap(slides, (map) => maps.add(map));
		return maps;
	};
	const deletedIn = (item: StackItem): Map<string, Values> =>
		(item.meta.get(key) as Map<string, Values> | undefined) ?? new Map<string, Values>();
	return {
		hold() {
			held = new Map();
			forEachMap(slides, (map, name) => held!.set(map, { name, values: valuesOf(ydoc, map) }));
		},
		record(item) {
			const now = present();
			const deleted = deletedIn(item);
			held?.forEach(({ name, values }, map) => {
				// Of a step with several changes, the undo goes back to before the first.
				if (!now.has(map) && !deleted.has(name)) {
					deleted.set(name, values);
				}
			});
			if (deleted.size > 0) {
				item.meta.set(key, deleted);
			}
		},
		release() {
			held = undefined;
		},
		present,
		fill(item, before) {
			const deleted = deletedIn(item);
			if (deleted.size === 0) {
				return;
			}
			forEachMap(slides, (map, name) => {
				if (before.has(map)) {
					return;
				}
				deleted.get(name)?.forEach((value, field) => {
					if (map.get(field) === undefined) {
						map.set(field, value);
					}
				});
			});
		},
	};
}
