// The undo history of one person in a shared drawing: a Y.UndoManager over their own edits. Yjs
// replays single entries; a drawing needs more, done in the same transaction so that peers never
// see the step in between and the opposite step takes it back too:
//   - what the edit added goes whole, also where a collaborator has rewritten part of it since;
//   - an entry the edit replaced is never left absent when Yjs cannot restore the earlier value;
//   - what others still use stays (repair.ts).
// A step that changes nothing, because collaborators' work stands on everything it touched, is
// used up by itself: Yjs alone would go on and undo the edit before it.
import * as Y from 'yjs';
import type { RoomMemory } from './memory';
import { dropShape, repairDrawing } from './repair';
import { FRAME_CELLS, numberIn, withValue } from './repair-frames';
import {
	type CellEntry,
	type SharedDrawing,
	cellEntry,
	sameRecord,
	shapeEntry,
	sharedTypes,
} from './schema';

const CHANGES = 'visio:changes';
interface Change {
	map: Y.Map<unknown>;
	key: string;
	action: string;
	/** The value the step left, and the one it replaced. */
	after: unknown;
	old?: unknown;
	/** What undoing the step gives when Yjs cannot: known for a step that is itself an undo. */
	before?: unknown;
}

export interface DrawingUndo {
	manager: Y.UndoManager;
	/** Undoes or redoes the last edit; false when nothing changed. */
	replay(kind: 'undo' | 'redo'): boolean;
}

/** The position its author wrote: the group it counts from and its value. */
const written = (cell: CellEntry | undefined): [string, number] | undefined => {
	const value = numberIn(cell);
	return cell?.w ?? (cell?.p === undefined || value === undefined ? undefined : [cell.p, value]);
};

/**
 * Takes back the positions of a step that a repair has expressed in another group since: Yjs sees
 * someone else's value there and leaves it. The repair that follows expresses the earlier position
 * in the group the shape is in now.
 */
function takeBackMoves({ cells, shapes }: SharedDrawing, step: readonly Change[]): void {
	for (const { map, key, after, old } of step) {
		const slash = key.lastIndexOf('/c/');
		if (map !== cells || slash < 0 || !FRAME_CELLS.has(key.slice(slash + 1))) continue;
		const [now, mine, before] = [map.get(key), after, old].map(cellEntry);
		const from = written(mine);
		if (!now?.w || !before || !from || !sameRecord({ w: now.w }, { w: from })) continue;
		// A step that changed the group too gives back the group first.
		if (step.some((c) => c.map === shapes && c.key === key.slice(0, slash))) continue;
		map.set(key, { ...before, p: before.p ?? from[0] });
		// The other coordinate as its author wrote it: together they are one point in one group.
		const other = key.replace(/[XY]$/, (axis) => (axis === 'X' ? 'Y' : 'X'));
		const beside = other === key ? undefined : cellEntry(cells.get(other));
		if (!beside?.w || step.some((c) => c.map === map && c.key === other)) continue;
		const { w, ...rest } = beside;
		cells.set(other, { ...rest, xml: withValue(rest.xml!, w[1], true), p: w[0] });
	}
}

export function drawingUndo(
	doc: Y.Doc,
	shared: SharedDrawing,
	origin: unknown,
	memory: RoomMemory,
): DrawingUndo {
	const manager = new Y.UndoManager(
		// Picture bytes are stored once per hash and never removed, so no undo may take them away.
		sharedTypes(shared).filter((type) => type !== shared.blobs),
		{ trackedOrigins: new Set([origin]), captureTimeout: 0 },
	);
	/** The changes of the step being replayed. */
	let replayed: readonly Change[] = [];
	manager.on('stack-item-added', ({ stackItem, changedParentTypes }) => {
		const changes: Change[] = [];
		for (const [type, events] of changedParentTypes)
			for (const event of events)
				for (const [key, { action, oldValue: old }] of event.changes.keys) {
					if (action === 'delete') continue;
					const map = type as unknown as Y.Map<unknown>;
					const after = map.get(key);
					// Undone where someone had removed it: still a change of the value, not an addition.
					const undone = replayed.find((c) => c.map === map && c.key === key);
					changes.push(
						undone?.action === 'update'
							? { map, key, action: 'update', after, old, before: undone.after }
							: { map, key, action, after, old },
					);
				}
		stackItem.meta.set(CHANGES, changes);
	});
	const finish = (transaction: Y.Transaction, current: ReadonlyMap<string, unknown>): void => {
		const now = memory.record(transaction);
		// A shape that someone put in or out of a group since, or removed with its group, stays so.
		for (const [key, value] of current)
			if (value !== undefined) shared.shapes.set(key, value);
			else if (shared.shapes.has(key) && !shared.dead.has(key)) dropShape(shared, key);
		for (const { map, key, action, before } of replayed) {
			if (action === 'update') memory.refill(map, key, now, before);
			else if (!map.has(key)) continue;
			else if (map === shared.shapes) dropShape(shared, key);
			else if (map === shared.pages || map === shared.bodies || map === shared.masters)
				map.delete(key);
		}
		memory.record(transaction);
		repairDrawing(shared, memory);
	};
	return {
		manager,
		replay: (kind) => {
			const name = kind === 'undo' ? 'undoStack' : 'redoStack';
			const busy = kind === 'undo' ? 'undoing' : 'redoing';
			const step = manager[name].at(-1);
			if (!step) return false;
			const earlier = manager[name].splice(0, manager[name].length - 1);
			let changed = false;
			try {
				doc.transact((transaction) => {
					replayed = (step.meta.get(CHANGES) as Change[] | undefined) ?? [];
					const current = new Map<string, unknown>();
					for (const { map, key, action, after } of replayed) {
						if (map !== shared.shapes || action !== 'update') continue;
						const value = map.get(key);
						if (shapeEntry(value)?.parent !== shapeEntry(after)?.parent || value === undefined)
							current.set(key, value);
					}
					manager[kind]();
					takeBackMoves(shared, replayed);
					finish(transaction, current);
					changed = transaction.changed.size > 0;
					// The manager files the transaction as the opposite step when it ends.
					manager[busy] = true;
				}, manager);
			} finally {
				manager[busy] = false;
				replayed = [];
				manager[name].unshift(...earlier);
			}
			return changed;
		},
	};
}
