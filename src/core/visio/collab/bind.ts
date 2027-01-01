// Binds an open Visio drawing to a shared drawing. A local edit becomes one Yjs transaction tagged
// VISIO_EDIT_ORIGIN that writes only what the person changed; a transaction from anyone else (or
// from this binding's undo manager) rebuilds the package from the room and hands it to the editor
// outside its history. Undo is a Y.UndoManager tracking only local edits, so it never reverts a
// collaborator's work: route Ctrl+Z through the binding.
//
// The editor works on whole packages and its edits are asynchronous, so the binding is a small
// work loop: publish the local edit first (a rebuild would drop it), then rebuild from the room.
import type * as Y from 'yjs';
import type { LeftOutValue } from '../../collab/refusal';
import type { CollabSession } from '../../collab/session';
import type { DataLinkConflict } from './recordsets';
import { composeDrawing } from './compose';
import {
	commentMerging,
	connectorRepair,
	dataLinkMerging,
	loadConnectorRepair,
} from './connector-repair';
import { applyFixups } from './fixups';
import { DrawingKeys } from './keys';
import { fingerprint, isCommentsPart, isRecordsetsPart } from './package';
import { type ResolvedPage, readSharedDrawing } from './read';
import {
	SchemaVersionError,
	assertSchemaVersion,
	isSharedDrawingEmpty,
	mediaEntry,
	sharedDrawing,
	sharedTypes,
} from './schema';
import { snapshotDrawing } from './snapshot';
import { RoomMemory } from './memory';
import { repairDrawing } from './repair';
import { drawingUndo } from './undo';
import { writeSharedDrawing } from './write';

/** Origin of the binding's per-edit transactions (the ones its undo manager tracks). */
export const VISIO_EDIT_ORIGIN: unique symbol = Symbol('ooxml-core:visio:edit');
/** Origin of seeding writes, which are not undoable. */
export const VISIO_SYNC_ORIGIN: unique symbol = Symbol('ooxml-core:visio:sync');
/** Origin of the fix-ups that persist renumbered ids: not a local edit, so never in an undo history. */
export const VISIO_FIXUP_ORIGIN: unique symbol = Symbol('ooxml-core:visio:fixup');
const OWN = new Set<unknown>([VISIO_EDIT_ORIGIN, VISIO_SYNC_ORIGIN, VISIO_FIXUP_ORIGIN]);

/** What differs between the drawing last applied and the next one, when only page content does. */
export interface DrawingChange {
	/** Ids (`Page/@ID` in the package handed over) of the pages whose content changed. */
	pages: string[];
}

/** What the binding needs from the editor that shows the drawing. DOM-free. */
export interface DrawingEditor {
	/** The package of the open drawing, or undefined when none can be read now. */
	exportBytes(): Uint8Array | undefined;
	/**
	 * Replaces the open drawing with `bytes` as a step outside the local undo history. `change`
	 * is given only when the open drawing is exactly the one last applied and just the content of
	 * these pages differs (same page list, masters, styles, theme, media and other parts): the
	 * editor may then read only those pages. Without it, read the whole package.
	 */
	applyRemote(bytes: Uint8Array, change?: DrawingChange): Promise<void>;
	/** Called after the person edited or loaded a drawing (never for `applyRemote`). */
	onLocalChange(listener: () => void): () => void;
	/** Called whenever the editor may have stopped being busy. */
	onIdle(listener: () => void): () => void;
	/** True while the editor cannot export or accept a drawing. */
	busy(): boolean;
	/** Changes whenever the open drawing does. */
	version(): number;
}

/** What the binding needs from a collab session. */
export type DrawingCollabHost = Pick<CollabSession<object>, 'doc' | 'synced' | 'canWrite' | 'on'>;

export interface DrawingBindingOptions {
	/** Seed an empty room with the open drawing (default true; false for `intent: 'join'`). */
	seed?: boolean;
	/** A change could not be shared or applied. */
	onError?: (error: unknown) => void;
	/**
	 * Pictures in the room are left out of the drawing, because the path or type their author gave is
	 * not allowed. Told once for each entry (again when its author changes it); the entry stays in the
	 * room, for peers that can read it.
	 */
	onLeftOut?: (values: readonly LeftOutValue[]) => void;
	/** Concurrent keyed links left unlinked with their cached values after a refresh. */
	onDataLinkConflicts?: (links: readonly DataLinkConflict[]) => void;
	/** Part of every key this peer mints; defaults to the Yjs client id. */
	keyTag?: string;
	/**
	 * Runs `run` once after the current burst of remote transactions (default: a zero-delay timer).
	 * Remote changes that arrive before it runs share one rebuild. `idle()` waits for it, so a test
	 * that injects a manual scheduler must call `run` before awaiting `idle()`.
	 */
	schedule?: (run: () => void) => void;
}

export interface DrawingBinding {
	/**
	 * Undoes the last local edit (never a collaborator's). Resolves false when nothing changed:
	 * there is none, collaborators' later work stands on everything it touched, or the room takes
	 * no writes from here now (the step is then kept).
	 */
	undo: () => Promise<boolean>;
	redo: () => Promise<boolean>;
	canUndo: () => boolean;
	canRedo: () => boolean;
	/**
	 * What tells a shape from another one that takes over its id: the drawing the editor shows can
	 * lose the one and get the other in a single change. Undefined for a shape not shared yet.
	 */
	shapeKey: (pageId: string, shapeId: string) => string | undefined;
	/** Called whenever the undo or redo stack changes. */
	onHistoryChange: (listener: () => void) => () => void;
	/** Resolves when all queued publishing and applying has finished or is waiting on the editor. */
	idle: () => Promise<void>;
	dispose: () => void;
}

export function bindDrawingSession(
	host: DrawingCollabHost,
	editor: DrawingEditor,
	options: DrawingBindingOptions = {},
): DrawingBinding {
	const { doc } = host;
	const shared = sharedDrawing(doc);
	const types = sharedTypes(shared);
	const keys = new DrawingKeys(options.keyTag ?? doc.clientID.toString(36));
	const memory = new RoomMemory(shared);
	const history = drawingUndo(doc, shared, VISIO_EDIT_ORIGIN, memory);
	const { manager: undoManager } = history;
	const historyListeners = new Set<() => void>();
	const historyChanged = (): void => {
		for (const listener of [...historyListeners]) listener();
	};
	for (const event of ['stack-item-added', 'stack-item-popped', 'stack-cleared'] as const)
		undoManager.on(event, historyChanged);
	let disposed = false;
	let settled = false;
	let localDirty = false;
	let remoteDirty = false;
	let incompatible = false;
	let queued = false;
	let queuedDone: Promise<void> | undefined;
	const schedule =
		options.schedule ??
		((run: () => void) => {
			setTimeout(run, 0);
		});
	let running: Promise<void> | undefined;
	/** The pages the editor is being given: it asks about them before `keys` has them. */
	let arriving: readonly ResolvedPage[] | undefined;
	const report = (error: unknown): void => options.onError?.(error);

	/** The media entries told to `onLeftOut`, with the value each had. */
	let leftOut = new Map<string, unknown>();
	const reportedLinks = new WeakSet<object>();
	const reportLeftOut = (): void => {
		const now = new Map([...shared.media].filter(([, value]) => !mediaEntry(value)));
		const added = [...now].filter(
			([key, value]) => !leftOut.has(key) || leftOut.get(key) !== value,
		);
		leftOut = now;
		if (added.length) options.onLeftOut?.(added.map(() => ({ part: 'media', field: 'entry' })));
	};

	/** Fetches what merges comments. Without it (offline) their part is shared whole. */
	const fetchComments = async (): Promise<void> => {
		if (!commentMerging()) await loadConnectorRepair().catch(() => undefined);
	};
	const publish = async (): Promise<void> => {
		const bytes = editor.exportBytes();
		if (!bytes) return;
		keys.seeding = keys.known.size === 0 && isSharedDrawingEmpty(shared);
		const snapshot = await snapshotDrawing(bytes, keys);
		if (disposed) return;
		const commented = [...snapshot.parts].find(
			([path, data]) => isCommentsPart(path) && keys.partPrints.get(path) !== fingerprint(data),
		)?.[0];
		// Seeding does not wait: the entries are made before the first change of a comment.
		if (commented !== undefined && !keys.seeding) await fetchComments();
		if (disposed) return;
		// Only a drawing that fills an empty room is a seed; anything later is an undoable edit.
		const seed = isSharedDrawingEmpty(shared);
		doc.transact(() => {
			if (commented !== undefined)
				commentMerging()?.prepareComments(shared, commented, () => readSharedDrawing(shared));
			dataLinkMerging()?.prepareLinks(shared, () => readSharedDrawing(shared));
			memory.restore(snapshot, keys);
		}, VISIO_SYNC_ORIGIN);
		doc.transact(
			() => writeSharedDrawing(shared, snapshot, keys),
			seed ? VISIO_SYNC_ORIGIN : VISIO_EDIT_ORIGIN,
		);
		undoManager.stopCapturing();
	};

	const hasLines = (): boolean => {
		for (const key of shared.cells.keys()) if (key.endsWith('/c/BeginX')) return true;
		return false;
	};
	let fetching = false;
	/** Fetches what mends connectors, and rebuilds when it is there. No rebuild waits for it. */
	const fetchRepair = (): void => {
		if (fetching || connectorRepair() || !hasLines()) return;
		fetching = true;
		void loadConnectorRepair()
			.then(
				() => {
					if (disposed) return;
					remoteDirty = true;
					pump();
				},
				// The connectors stay as they are until a later rebuild can fetch it.
				() => undefined,
			)
			.finally(() => {
				fetching = false;
			});
	};
	const rebuild = async (): Promise<void> => {
		if (host.canWrite() && !isSharedDrawingEmpty(shared)) {
			assertSchemaVersion(shared);
			doc.transact(() => {
				repairDrawing(shared, memory);
				connectorRepair()?.(shared, memory);
			}, VISIO_FIXUP_ORIGIN);
			fetchRepair();
		}
		if (shared.comments.size) await fetchComments();
		const linked =
			shared.recordsets.size ||
			shared.rowMaps.size ||
			[...shared.parts.keys()].some(isRecordsetsPart);
		if (linked && !dataLinkMerging()) await loadConnectorRepair();
		if (disposed) return;
		const resolved = readSharedDrawing(shared);
		if (!resolved) return;
		// Give an older room its common baseline before two peers go offline and make edits.
		if (linked && host.canWrite())
			doc.transact(() => {
				dataLinkMerging()?.prepareLinks(shared, () => resolved);
				dataLinkMerging()?.prepareTables(shared, resolved);
			}, VISIO_SYNC_ORIGIN);
		reportLeftOut();
		// Persist renumbered ids (what every peer computes alike); the drawing itself is unchanged.
		if (resolved.fixups.length && host.canWrite())
			doc.transact(() => applyFixups(shared, resolved.fixups), VISIO_FIXUP_ORIGIN);
		const version = editor.version();
		// Nothing the room holds changed the drawing this editor already shows.
		if (keys.applied?.signature === resolved.signature && keys.applied.version === version) return;
		// Only page content differs from what the editor shows: let it read just those pages.
		const before = keys.applied;
		const change: DrawingChange | undefined =
			before && before.version === version && before.base === resolved.baseSignature
				? {
						pages: resolved.pages
							.filter((page) => before.pages.get(page.key) !== page.contentSignature)
							.map((page) => page.id),
					}
				: undefined;
		const composed = await composeDrawing(resolved, editor.exportBytes(), keys);
		if (disposed) return;
		if (editor.busy() || editor.version() !== version) {
			remoteDirty = true; // The person edited meanwhile: publish that, then rebuild again.
			return;
		}
		try {
			arriving = resolved.pages;
			await editor.applyRemote(composed.bytes, change);
		} catch (error) {
			arriving = undefined;
			if (editor.busy()) remoteDirty = true;
			else report(error);
			return;
		}
		composed.commit();
		arriving = undefined;
		keys.applied = {
			signature: composed.signature,
			version: editor.version(),
			base: resolved.baseSignature,
			pages: new Map(resolved.pages.map((page) => [page.key, page.contentSignature])),
		};
		if (!disposed && options.onDataLinkConflicts)
			dataLinkMerging()?.reportConflicts(resolved, reportedLinks, options.onDataLinkConflicts);
	};

	const blocked = (): boolean => disposed || incompatible || !settled || editor.busy();
	const pending = (): boolean =>
		!blocked() && ((localDirty && host.canWrite()) || (remoteDirty && !localDirty));

	const loop = async (): Promise<void> => {
		while (pending()) {
			try {
				if (localDirty) {
					localDirty = false;
					await publish();
				} else if (remoteDirty) {
					remoteDirty = false;
					await rebuild();
				}
			} catch (error) {
				// A room with another schema version is left alone: no writes, no rebuilds.
				if (error instanceof SchemaVersionError) incompatible = true;
				report(error);
			}
		}
	};
	const pump = (): void => {
		if (running || !pending()) return;
		running = loop().finally(() => {
			running = undefined;
			pump();
		});
	};

	const settle = (): void => {
		if (disposed || settled) return;
		if (isSharedDrawingEmpty(shared)) {
			if (!host.canWrite()) return;
			settled = true;
			if (options.seed !== false) {
				localDirty = editor.exportBytes() !== undefined || editor.busy();
			}
		} else {
			settled = true;
			localDirty = false; // The room wins over a drawing opened before joining.
			remoteDirty = true;
		}
		pump();
	};

	const queueRemote = (): void => {
		if (queued) return;
		queued = true;
		queuedDone = new Promise<void>((resolve) =>
			schedule(() => {
				queued = false;
				remoteDirty = true;
				resolve();
				pump();
			}),
		);
	};

	const afterTransaction = (transaction: Y.Transaction): void => {
		if (disposed) return;
		memory.record(transaction);
		if (OWN.has(transaction.origin)) return;
		const changed = transaction.changed as Map<unknown, unknown>;
		if (!types.some((type) => changed.has(type))) return;
		if (!settled) {
			if (!isSharedDrawingEmpty(shared)) settle();
			return;
		}
		queueRemote();
	};
	doc.on('afterTransaction', afterTransaction);

	const stops = [
		editor.onLocalChange(() => {
			if (disposed) return;
			localDirty = true;
			pump();
		}),
		editor.onIdle(pump),
		host.on('ready', settle),
		host.on('synced', () => {
			settle();
			pump();
		}),
	];
	if (host.synced || host.canWrite()) settle();

	const idle = async (): Promise<void> => {
		while (running || queued) {
			if (queued) await queuedDone;
			if (running) await running;
		}
	};
	const replay = async (kind: 'undo' | 'redo'): Promise<boolean> => {
		await idle();
		// An undo writes to the room: only where any other edit could.
		if (disposed || incompatible || !host.canWrite()) return false;
		const changed = history.replay(kind);
		historyChanged();
		await idle();
		return changed;
	};

	return {
		undo: () => replay('undo'),
		redo: () => replay('redo'),
		canUndo: () => undoManager.undoStack.length > 0,
		canRedo: () => undoManager.redoStack.length > 0,
		shapeKey: (pageId, shapeId) => {
			const next = arriving?.find((item) => item.id === pageId);
			const page = arriving ? next?.key : keys.findPage(pageId);
			if (page === undefined) return undefined;
			const key = next
				? next.shapes.find((shape) => shape.id === shapeId)?.key
				: keys.findShape(page, shapeId);
			return key === undefined ? undefined : `${page}/${key}`;
		},
		onHistoryChange: (listener) => {
			historyListeners.add(listener);
			return () => historyListeners.delete(listener);
		},
		idle,
		dispose: () => {
			if (disposed) return;
			disposed = true;
			doc.off('afterTransaction', afterTransaction);
			for (const stop of stops) stop();
			undoManager.destroy();
			historyListeners.clear();
		},
	};
}
