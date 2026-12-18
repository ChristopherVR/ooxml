// The undo history of one person in a shared drawing: a Y.UndoManager over their own edits. Two
// things Yjs leaves to its user are decided here.
//
// - An edit that replaced a value is undone by putting the earlier value back. When Yjs cannot (a
//   collaborator's write stands in between) it would still delete the newer value, which leaves a
//   shape without, say, its position. Such a value stays instead.
// - Masters, pictures and the list of masters are used by shapes of everyone. Undoing the edit
//   that brought one in keeps it while something else in the drawing uses it.
import * as Y from 'yjs';
import { usedByOthers } from './shared-use';
import { type SharedDrawing, sharedTypes } from './schema';

const REPLACED = 'visio:replaced';
type Replaced = Map<unknown, Set<string>>;

export interface DrawingUndo {
	manager: Y.UndoManager;
	/** Undoes or redoes the last edit; false when there is none. */
	replay(kind: 'undo' | 'redo'): boolean;
}

export function drawingUndo(
	shared: SharedDrawing,
	origin: unknown,
	isOwnKey: (key: string) => boolean,
): DrawingUndo {
	/** The stack being replayed, and what it held before. */
	let replaying:
		| { stack: 'undoStack' | 'redoStack'; items: Y.UndoManager['undoStack'] }
		| undefined;
	let inUse: ((map: unknown, key: string) => boolean) | undefined;
	const manager: Y.UndoManager = new Y.UndoManager(
		// Picture bytes are stored once per hash and never removed, so no undo may take them away.
		sharedTypes(shared).filter((type) => type !== shared.blobs),
		{
			trackedOrigins: new Set([origin]),
			captureTimeout: 0,
			deleteFilter: (item) => {
				const key = item.parentSub;
				if (key === null || !replaying) return true;
				// Yjs pops an item before it replays it: the one being replayed is the first missing.
				const step = replaying.items[manager[replaying.stack].length];
				const replaced = step?.meta.get(REPLACED) as Replaced | undefined;
				if (replaced?.get(item.parent)?.has(key)) return false;
				inUse ??= usedByOthers(shared, isOwnKey);
				return !inUse(item.parent, key);
			},
		},
	);
	manager.on('stack-item-added', ({ stackItem, changedParentTypes }) => {
		const replaced: Replaced = new Map();
		for (const [type, events] of changedParentTypes)
			for (const event of events)
				for (const [key, change] of event.changes.keys)
					if (change.action === 'update')
						replaced.set(type, (replaced.get(type) ?? new Set()).add(key));
		stackItem.meta.set(REPLACED, replaced);
	});
	return {
		manager,
		replay: (kind) => {
			const stack = kind === 'undo' ? 'undoStack' : 'redoStack';
			if (!manager[stack].length) return false;
			replaying = { stack, items: [...manager[stack]] };
			try {
				if (kind === 'undo') manager.undo();
				else manager.redo();
			} finally {
				replaying = undefined;
				inUse = undefined;
			}
			return true;
		},
	};
}
