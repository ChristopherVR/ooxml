/**
 * collaboration-history-moves.ts: what a room's undo and redo keep when they reverse a move or a
 * grouping.
 *
 * Yjs has no move, so moving a slide or a shape writes a new copy of it and deletes the old one.
 * Undoing that brings the old copy back, without anything collaborators changed on the new one
 * since: their edits were reverted, a slide they had deleted came back, and one they had moved
 * again was there twice. This records what each moved slide looked like right after the move and,
 * after the undo, puts back what others did to it since (outside every undo history). Grouping and
 * ungrouping are the same: the shapes are written again, inside the group or beside it.
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { Doc, UndoManager } from 'yjs';

import { getAssetsMap } from '../collaboration-assets';
import type { EditStep } from '../collaboration-reconcile';
import {
	notedEdits,
	rebaseSlides,
	reconcileSlideYMap,
	roomEdits,
} from '../collaboration-reconcile';
import type { YArrayLike, YDocLike, YjsFactories, YMapLike } from '../collaboration-sync';
import { readSlideFromYMap, YDOC_SLIDES_KEY } from '../collaboration-sync';
import { createDeletedValues } from './collaboration-history-restore';

/** Origin of the repairs: no editor's own edit, so no undo history records them. */
export const MOVE_REPAIR_ORIGIN = 'pptx-viewer:move-repair';

type StackItem = UndoManager['undoStack'][number];
/** The moved slides of one undo step, as they were right after it. */
type MovedSlides = Map<string, PptxSlide>;

const idOf = (map: unknown): string | undefined => {
	const id = (map as YMapLike | undefined)?.get?.('id');
	return typeof id === 'string' ? id : undefined;
};

const entriesOf = (list: unknown): YMapLike[] =>
	((list as YArrayLike | undefined)?.toArray?.() ?? []) as YMapLike[];

/** The maps of groups, noted while they are there: a deleted one can no longer be read. */
const groupMaps = new WeakSet<YMapLike>();

/** The map of every slide and shape by id; the first copy counts, as for every reader. */
function indexMaps(slides: YArrayLike): Map<string, Map<string, YMapLike>> {
	const index = new Map<string, Map<string, YMapLike>>();
	for (const slide of entriesOf(slides)) {
		const slideId = idOf(slide);
		if (slideId === undefined || index.has(slideId)) {
			continue;
		}
		const maps = new Map([['', slide]]);
		for (const element of entriesOf(slide.get('elements'))) {
			const id = idOf(element);
			if (id && !maps.has(id)) {
				maps.set(id, element);
				if (element.get('type') === 'group') {
					groupMaps.add(element);
				}
			}
		}
		index.set(slideId, maps);
	}
	return index;
}

/** Whether shapes went into a new group, or came out of one that is gone. */
function isRegrouped(before: Map<string, YMapLike>, now: Map<string, YMapLike>): boolean {
	const isGroupOnlyIn = (maps: Map<string, YMapLike>, other: Map<string, YMapLike>): boolean =>
		[...maps].some(([id, map]) => !other.has(id) && groupMaps.has(map));
	return isGroupOnlyIn(now, before) || isGroupOnlyIn(before, now);
}

/** Delete the copies the undo brought back of items that others moved again: theirs stays. */
function dropRestoredCopies(list: YArrayLike, current: (id: string) => YMapLike | undefined): void {
	const entries = entriesOf(list);
	const present = new Set(entries);
	for (let i = entries.length - 1; i >= 0; i--) {
		const id = idOf(entries[i]);
		const kept = id === undefined ? undefined : current(id);
		if (kept && kept !== entries[i] && present.has(kept)) {
			list.delete(i, 1);
		}
	}
}

export interface MoveRepair {
	/** Run one undo or redo step, keeping what others changed on the slides it moves back. */
	step(run: () => void): void;
	destroy(): void;
}

export function createMoveRepair(
	doc: Doc,
	manager: UndoManager,
	factories: YjsFactories | undefined,
): MoveRepair {
	const ydoc = doc as unknown as YDocLike;
	const slides = ydoc.getArray(YDOC_SLIDES_KEY);
	const key = Symbol('moved-slides');
	const editsKey = Symbol('noted-edits');
	/** How many of this page's noted edits belong to a step already, or to none. */
	let counted = notedEdits(ydoc).size;
	const assets = getAssetsMap(ydoc);
	let known = indexMaps(slides);
	const deletedValues = createDeletedValues(ydoc, slides);
	/** A slide as every reader sees it, with the changes `edits` still has to merge. */
	const read = (map: YMapLike, edits = roomEdits(ydoc)): PptxSlide =>
		readSlideFromYMap(map, assets, undefined, edits);

	const movedIn = (item: StackItem): MovedSlides | undefined =>
		item.meta.get(key) as MovedSlides | undefined;

	const editsIn = (item: StackItem | undefined): EditStep['edits'] =>
		(item?.meta.get(editsKey) as EditStep['edits'] | undefined) ?? [];

	/**
	 * Remember which edits this step noted, and the slides it moved (or moved a shape on), as they
	 * are now.
	 */
	const record = ({ stackItem }: { stackItem: StackItem }): void => {
		deletedValues.record(stackItem);
		const noted = [...notedEdits(ydoc)].slice(counted);
		if (noted.length > 0) {
			stackItem.meta.set(editsKey, [...editsIn(stackItem), ...noted]);
		}
		const moved: MovedSlides = movedIn(stackItem) ?? new Map();
		const now = indexMaps(slides);
		const edits = roomEdits(ydoc);
		for (const [slideId, maps] of now) {
			const before = known.get(slideId);
			const rebuilt =
				[...maps].some(([id, map]) => (before?.get(id) ?? map) !== map) ||
				(before !== undefined && isRegrouped(before, maps));
			if (rebuilt || moved.has(slideId)) {
				moved.set(slideId, read(maps.get('')!, edits));
			}
		}
		// A slide this step moved and then deleted has no state of its own to keep: undo restores it
		// as it is. One that a collaborator deleted was gone before this transaction, and stays gone.
		for (const id of moved.keys()) {
			if (known.has(id) && !now.has(id)) {
				moved.delete(id);
			}
		}
		known = now;
		if (moved.size > 0) {
			stackItem.meta.set(key, moved);
		}
	};
	const isOwn = (origin: unknown): boolean =>
		manager.trackedOrigins.has(origin) || origin === manager;
	const hold = ({ origin }: { origin: unknown }): void => {
		if (isOwn(origin)) {
			deletedValues.hold();
		}
	};
	const refresh = (transaction: { changed: Map<unknown, unknown>; origin: unknown }): void => {
		deletedValues.release();
		counted = notedEdits(ydoc).size;
		// What a collaborator changes next to a move must not count as part of it: the next own edit
		// starts a step of its own instead of joining the move's, whose state would then include it.
		const last = manager.undoStack.at(-1);
		if (!isOwn(transaction.origin) && transaction.changed.size > 0 && last && movedIn(last)) {
			manager.stopCapturing();
		}
		if ([...transaction.changed.keys()].some((type) => 'toArray' in (type as object))) {
			known = indexMaps(slides);
		}
	};
	manager.on('stack-item-added', record);
	manager.on('stack-item-updated', record);
	// Registered after the manager, so `record` still sees the maps from before the transaction.
	doc.on('afterTransaction', refresh);
	doc.on('beforeTransaction', hold);

	const repair = (
		moved: MovedSlides,
		before: Map<string, PptxSlide>,
		maps: Map<string, Map<string, YMapLike>>,
		yjs: YjsFactories,
		undone: ReadonlySet<string>,
	): Set<string> => {
		const repaired = new Set<string>();
		const edits = roomEdits(ydoc, slides);
		dropRestoredCopies(slides, (id) => (moved.has(id) ? maps.get(id)?.get('') : undefined));
		const entries = entriesOf(slides);
		for (let i = entries.length - 1; i >= 0; i--) {
			const map = entries[i];
			const id = idOf(map);
			const base = id === undefined ? undefined : moved.get(id);
			if (id === undefined || !base) {
				continue;
			}
			const room = before.get(id);
			if (!room) {
				slides.delete(i, 1);
				continue;
			}
			dropRestoredCopies(map.get('elements') as YArrayLike, (shape) => maps.get(id)?.get(shape));
			if (JSON.stringify(room) === JSON.stringify(base)) {
				continue;
			}
			// As the undo left it: with others' noted changes, without the ones it took back.
			const [kept] = rebaseSlides([base], [read(map, roomEdits(ydoc, undefined, undone))], [room]);
			if (kept) {
				reconcileSlideYMap(map, kept, yjs, assets, undefined, edits);
				repaired.add(id);
			}
		}
		return repaired;
	};

	return {
		step(run) {
			const edits = roomEdits(ydoc, slides);
			const maps = indexMaps(slides);
			const present = deletedValues.present();
			const before = new Map<string, PptxSlide>();
			const items = [...manager.undoStack, ...manager.redoStack];
			for (const id of new Set(items.flatMap((item) => [...(movedIn(item)?.keys() ?? [])]))) {
				const map = maps.get(id)?.get('');
				if (map) {
					before.set(id, read(map));
				}
			}
			let popped: { stackItem: StackItem; type: 'undo' | 'redo' } | undefined;
			let opposite: StackItem | undefined;
			const onAdded = ({ stackItem }: { stackItem: StackItem }): void => {
				opposite = stackItem;
			};
			const onPopped = (event: NonNullable<typeof popped>): void => {
				popped = event;
			};
			manager.on('stack-item-popped', onPopped);
			manager.on('stack-item-added', onAdded);
			try {
				run();
			} finally {
				manager.off('stack-item-popped', onPopped);
				manager.off('stack-item-added', onAdded);
			}
			if (!popped) {
				return;
			}
			const { stackItem, type } = popped;
			const moved = factories && movedIn(stackItem);
			const step: EditStep = { edits: editsIn(stackItem), isRedo: type === 'redo' };
			opposite?.meta.set(editsKey, step.edits);
			doc.transact(() => {
				deletedValues.fill(stackItem, present);
				const undone = new Set(step.isRedo ? [] : step.edits.map(([id]) => id));
				edits.undone(
					slides,
					step,
					moved && factories && repair(moved, before, maps, factories, undone),
				);
			}, MOVE_REPAIR_ORIGIN);
			if (!moved) {
				return;
			}
			// The opposite step starts from the repaired slides. Older steps keep the state they left:
			// what others changed since then is still to be kept when they are undone.
			const states = opposite && movedIn(opposite);
			for (const id of [...(states?.keys() ?? [])]) {
				const map = moved.has(id) ? known.get(id)?.get('') : undefined;
				if (map) {
					states?.set(id, read(map));
				}
			}
		},
		destroy() {
			manager.off('stack-item-added', record);
			manager.off('stack-item-updated', record);
			doc.off('afterTransaction', refresh);
			doc.off('beforeTransaction', hold);
		},
	};
}
