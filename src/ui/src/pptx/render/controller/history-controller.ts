/**
 * The undo/redo history controller every binding uses.
 *
 * Before this module each binding wrapped the core `EditorHistory` stack its
 * own way (React kept a second, hand-written stack), and the default depth had
 * drifted to 100 in two bindings and 120 in two others. This controller is the
 * one place that owns the stack, its default depth
 * ({@link DEFAULT_EDITOR_HISTORY_DEPTH}) and the observable flags the chrome
 * reads (`canUndo`, `canRedo`, the two labels), following the controller
 * convention in `./controller`.
 *
 * Snapshots follow the core's pre-mutation model: `record` takes the state
 * from BEFORE the edit, and the caller passes already-cloned values.
 *
 * @module render/controller/history-controller
 */

import {
	DEFAULT_EDITOR_HISTORY_DEPTH,
	EditorHistory,
} from 'ooxml-core/pptx/editor/render/editor-history';
import type { UndoRedoResult } from 'ooxml-core/pptx/editor/render/editor-history';

import type { CollaborationHistory } from './collaboration-history';
import type { PptxController } from './controller';
import { createControllerStore } from './controller';
import { createHistorySelections } from './history-selection';
import type { HistorySelection } from './history-selection';

/**
 * The labels' value while a room's history is held back in a master view: a translation key the
 * title bar shows as it is, as the reason Undo and Redo are off.
 */
export const MASTER_UNDO_IN_ROOM = 'pptx.toolbar.undoMasterInRoom';

/** What the chrome reads from the history (Undo/Redo buttons, tooltips). */
export interface EditorHistoryState {
	readonly canUndo: boolean;
	readonly canRedo: boolean;
	/** The action Undo would revert; undefined when none or unlabelled. */
	readonly undoLabel: string | undefined;
	/** The action Redo would re-apply; undefined when none or unlabelled. */
	readonly redoLabel: string | undefined;
	/** Entries on the undo stack. */
	readonly depth: number;
	/** The maximum number of undo entries kept. */
	readonly maxDepth: number;
	/** Counts committed edits: every record, and every undo or redo that applied. */
	readonly revision: number;
}

/** Options for {@link createEditorHistoryController}. */
export interface EditorHistoryControllerOptions<T = unknown> {
	/** Record changes that only a transition between two complete snapshots can identify. */
	restore?: (current: T, recorded: T) => T;
	/** Maximum undo depth; defaults to {@link DEFAULT_EDITOR_HISTORY_DEPTH}. */
	maxDepth?: number;
	/** What is selected now. With it, undo and redo say what to select (`history-selection`). */
	selection?: () => HistorySelection;
}

/** The step to restore, and what to select in it. */
export interface HistoryStepResult<T> extends UndoRedoResult<T> {
	readonly selection?: HistorySelection | undefined;
}

/** The shared undo/redo stack plus its observable state. */
export interface EditorHistoryController<T> extends PptxController<EditorHistoryState> {
	/**
	 * Push the pre-edit `snapshot` and clear the redo stack. `selection` is for a binding that
	 * records after the edit: what was selected before it.
	 */
	record(snapshot: T, label?: string, selection?: HistorySelection): void;
	/** Step back: stores `current` for redo and returns the entry to restore. */
	undo(current: T): HistoryStepResult<T> | undefined;
	/** Step forward: stores `current` for undo and returns the entry to restore. */
	redo(current: T): HistoryStepResult<T> | undefined;
	/**
	 * A command was picked and waits for its code. Undo takes it back: on its own when nothing was
	 * edited since the pick, else along with the edit it reverts; {@link clear} takes it back too.
	 * Returns the function that ends the wait, which the command calls before it records its step.
	 */
	holdPending(cancel: () => void): () => void;
	/** Drop both stacks (a new document was loaded). */
	clear(): void;
	/**
	 * Drop every undo and redo step that would bring back a state `reaches` matches, with the
	 * steps behind it (the core `EditorHistory.forget`): after a change the stack cannot reverse,
	 * such as a Slide Master view command that removed a layout from the package.
	 */
	forget(reaches: (snapshot: T) => boolean): void;
	/**
	 * Replace every stored snapshot with `map(snapshot)` (the core `EditorHistory.rewrite`): no
	 * step, label or revision changes. A progressive open fills arrived slides this way.
	 */
	rewrite(map: (snapshot: T) => T): void;
	/** Apply File > Options "Maximum number of undos"; trims the oldest entries. */
	setMaxDepth(maxDepth: number): void;
	/**
	 * Route Undo and Redo through a room's own history while one is attached (`null` detaches).
	 * The room history reverts only this editor's operations in the shared document, so a
	 * participant's later edit survives. While attached, `undo` and `redo` return `undefined`
	 * (nothing to restore: the document observer applies the result) and `record` is ignored.
	 * Returns the detach function.
	 */
	attachCollaboration(history: CollaborationHistory | null): () => void;
	/**
	 * Say whether a master view is open. The masters are not shared, so a room's history cannot
	 * undo their edits; while both are the case Undo and Redo are off, rather than taking back an
	 * edit on a slide that is not in view.
	 */
	setMasterView(open: boolean): void;
}

function clampDepth(depth: number | undefined): number {
	const value = depth ?? DEFAULT_EDITOR_HISTORY_DEPTH;
	return Number.isFinite(value) ? Math.max(1, Math.floor(value)) : DEFAULT_EDITOR_HISTORY_DEPTH;
}

/** Build a history controller over the core `EditorHistory` stack. */
export function createEditorHistoryController<T>(
	options: EditorHistoryControllerOptions<T> = {},
): EditorHistoryController<T> {
	let maxDepth = clampDepth(options.maxDepth);
	const stack = new EditorHistory<T>({ maxDepth });
	const selections = createHistorySelections<T>(options.selection);
	let revision = 0;

	let room: CollaborationHistory | null = null;
	let unsubscribeRoom: (() => void) | null = null;
	let masterView = false;

	/** The waiting command, and whether something was edited since it was picked. */
	let pending: { cancel: () => void; edited: boolean } | null = null;

	const read = (): EditorHistoryState => ({
		...readStacks(),
		...(pending && !pending.edited && { canUndo: true, undoLabel: undefined }),
		depth: stack.depth,
		maxDepth,
		revision,
	});
	const readStacks = () => ({
		...(room
			? {
					canUndo: !masterView && room.getSnapshot().canUndo,
					canRedo: !masterView && room.getSnapshot().canRedo,
					undoLabel: masterView ? MASTER_UNDO_IN_ROOM : undefined,
					redoLabel: masterView ? MASTER_UNDO_IN_ROOM : undefined,
				}
			: {
					canUndo: stack.canUndo,
					canRedo: stack.canRedo,
					undoLabel: stack.undoLabel || undefined,
					redoLabel: stack.redoLabel || undefined,
				}),
	});
	const store = createControllerStore<EditorHistoryState>(read());
	const sync = (): void => {
		const next = read();
		const current = store.getSnapshot();
		const same = (Object.keys(next) as (keyof EditorHistoryState)[]).every(
			(key) => next[key] === current[key],
		);
		if (!same) {
			store.set(next);
		}
	};

	const step = (direction: 'undo' | 'redo', current: T): HistoryStepResult<T> | undefined => {
		const result = stack[direction](current);
		if (!result) {
			return undefined;
		}
		const moved = selections.move(direction, result.snapshot, current);
		// A master view has no slide to go back to.
		const selection = masterView ? undefined : moved;
		revision += 1;
		sync();
		const snapshot = options.restore?.(current, result.snapshot) ?? result.snapshot;
		return { ...result, snapshot, ...(selection && { selection }) };
	};

	const stepRoom = (available: boolean, apply: () => void): undefined => {
		if (available) {
			apply();
			revision += 1;
			sync();
		}
		return undefined;
	};

	return {
		getSnapshot: store.getSnapshot,
		subscribe: store.subscribe,
		record(snapshot, label = '', selection) {
			if (pending) pending.edited = true;
			if (room) {
				return;
			}
			stack.record(snapshot, label);
			selections.record(snapshot, selection);
			revision += 1;
			sync();
		},
		undo(current) {
			if (pending) {
				const { cancel, edited } = pending;
				cancel();
				if (!edited) return undefined;
			}
			if (room) {
				return stepRoom(read().canUndo, () => room?.undo());
			}
			return step('undo', current);
		},
		redo(current) {
			if (pending) pending.edited = true;
			if (room) {
				return stepRoom(read().canRedo, () => room?.redo());
			}
			return step('redo', current);
		},
		holdPending(cancel) {
			const own = { cancel, edited: false };
			pending = own;
			sync();
			return () => {
				if (pending === own) {
					pending = null;
					sync();
				}
			};
		},
		clear() {
			pending?.cancel();
			stack.clear();
			room?.clear();
			sync();
		},
		attachCollaboration(next) {
			unsubscribeRoom?.();
			unsubscribeRoom = null;
			stack.clear();
			room = next;
			if (next) {
				unsubscribeRoom = next.subscribe(sync);
			}
			sync();
			return () => {
				if (room === next) {
					unsubscribeRoom?.();
					unsubscribeRoom = null;
					room = null;
					sync();
				}
			};
		},
		setMasterView(open) {
			masterView = open;
			sync();
		},
		forget(reaches) {
			stack.forget(reaches);
			sync();
		},
		rewrite: (map) =>
			stack.rewrite((snapshot) => {
				const next = map(snapshot);
				selections.carry(snapshot, next);
				return next;
			}),
		setMaxDepth(next) {
			maxDepth = clampDepth(next);
			stack.setMaxDepth(maxDepth);
			sync();
		},
	};
}
