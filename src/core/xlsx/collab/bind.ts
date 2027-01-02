// Binds an xlsx edit session to a shared workbook. Every local edit becomes one Yjs transaction
// tagged XLSX_EDIT_ORIGIN that writes only what differs; remote transactions are applied to the
// session through `applyExternal` (outside its history). Undo is a Y.UndoManager tracking only
// local edits, so it never reverts a collaborator's work: route Ctrl+Z through the binding.
import * as Y from 'yjs';
import type { LeftOutValue } from '../../collab/refusal';
import type { CollabSession } from '../../collab/session';
import type { CellRange } from '../address';
import type { ExternalChange } from '../edit/external';
import { movedPanes, movePanes, type PaneMove } from '../freeze';
import { forEachCellInRange } from '../cells';
import type { PivotTable, Workbook } from '../model';
import type { redrawPivots, RedrawResult } from '../edit/pivot-redraw';
import type { EditSession, WorkbookChange } from '../edit/types';
import { trimPivotFills } from '../pivot/output-marks';
import {
	setRoomUnread,
	setSheetRecoveryPending,
	bindSharedView,
	REDRAW_PIVOTS,
	requireDefaultView,
	UNREAD_ROOM,
	wasShared,
} from '../shared-view';
import { applyShared } from './apply';
import { withDefaultViews } from './default-state';
import { collectDirty, emptyDirty, isDirty, mayRename, sheetDirty } from './dirty';
import { mergedPivots, restoreUndone, type UndoneStep } from './pivot-merges';
import { type XlsxPresence, type RemoteSelection, resolveSelections } from './presence';
import { mapViewRows } from './view-rows';
import { formatRange } from '../address';
import { drawnListOf, FILE_LISTS, KIT_LISTS, type KitList } from '../share/drawn';
import { drawingShareState } from '../share/state';
import { holdOwnItems } from './own-items';
import {
	ALL_RULES,
	SHARED_TOPS,
	STAMPS,
	type Stamp,
	changedKeys,
	sharedTypes,
	sharedWorkbook,
	shares,
} from './schema';
import { missingVisibleSheet, SheetKeys, sheetEntries } from './sheets';
import { electedSheet, holdDeletedSheet, restoreDeletedSheetNames } from './sheet-recovery';
import { noteNames } from './table-ids';
import {
	beginSharing,
	deleteSharedCells,
	isEmptyCell,
	missingFits,
	restoreVisibleSheet,
	shareAll,
	type WriteScope,
	writeDeferredCalculation,
	writeWorkbook,
} from './write';

/** Origin of the binding's per-edit transactions (the ones its undo manager tracks). */
export const XLSX_EDIT_ORIGIN: unique symbol = Symbol('ooxml-core:xlsx:edit');
/** Origin of seeding and catch-up writes, which are not undoable. */
export const XLSX_SYNC_ORIGIN: unique symbol = Symbol('ooxml-core:xlsx:sync');

/** What the binding needs from a collab session (a `CollabSession<XlsxPresence>` satisfies it). */
export type WorkbookCollabHost = Pick<
	CollabSession<XlsxPresence>,
	'doc' | 'synced' | 'canWrite' | 'on' | 'updatePresence' | 'peers'
>;

export interface WorkbookBindingOptions {
	/** A remote change, or something that followed from it here, failed. */
	onError?: (error: unknown) => void;
	/**
	 * The sheets or cells of the room could not be read. They are read again in full, at once and
	 * after each further change; until that succeeds the workbook cannot be edited and sends
	 * nothing, but what is here can be saved. `message` is the English sentence to show for it.
	 */
	onUnread?: (message: string) => void;
	/**
	 * Values a collaborator wrote that fail their field's check (a script link target, a malformed
	 * cell) were left out of a remote change, listed once per change.
	 */
	onLeftOut?: (values: readonly LeftOutValue[]) => void;
	/**
	 * After people changed one PivotTable at the same moment, these still show cells that their
	 * definition does not give (somebody's own content is in the way): they need a refresh.
	 */
	onMixedPivots?: (names: readonly string[]) => void;
}

export interface WorkbookBinding {
	/** Undo the last local edit (never a collaborator's). Returns false when there is none. */
	undo: () => boolean;
	redo: () => boolean;
	canUndo: () => boolean;
	canRedo: () => boolean;
	/** Publish the local selection (sheet index and range) to collaborators. */
	setSelection: (sheet: number, range: CellRange) => void;
	/** Collaborators' selections, resolved to local sheet indexes. */
	remoteSelections: () => RemoteSelection[];
	/** The shared key of a local sheet, and back. */
	sheetKey: (sheet: number) => string | undefined;
	sheetIndex: (key: string) => number | undefined;
	/**
	 * Whether these drawings can be grouped or ungrouped without one vanishing for somebody: each is
	 * in the room (or is a group) and nobody is there with a build that does not read groups.
	 */
	canGroup: (sheet: number, drawings: readonly number[]) => boolean;
	dispose: () => void;
}

const WHOLE_WORKBOOK = new Set(['sheets', 'structure', 'names', 'batch', 'undo', 'redo']);

/** The part of the shared workbook a local change has to reconcile. */
export function scopeOf(change: WorkbookChange): WriteScope {
	if (change.structural || change.sheet === undefined || WHOLE_WORKBOOK.has(change.kind))
		return { kind: 'all' };
	if ((change.kind === 'cells' || change.kind === 'format') && change.ranges?.length)
		return { kind: 'sheet', sheet: change.sheet, ranges: change.ranges };
	return { kind: 'sheet', sheet: change.sheet };
}

/** Whether what `scopeOf(change)` sends can hold the result of a formula. */
function sendsResults(workbook: Workbook, change: WorkbookChange): boolean {
	const scope = scopeOf(change);
	const sheet = scope.kind === 'sheet' ? workbook.sheets[scope.sheet] : undefined;
	if (scope.kind !== 'sheet' || !sheet || !scope.ranges) return true;
	let found = false;
	for (const range of scope.ranges)
		forEachCellInRange(sheet, range, (cell) => {
			found ||= cell.formula !== undefined;
		});
	return found;
}

export function bindWorkbookSession(
	host: WorkbookCollabHost,
	edit: EditSession,
	options: WorkbookBindingOptions = {},
): WorkbookBinding {
	const { doc } = host;
	const shared = sharedWorkbook(doc);
	const types = sharedTypes(shared);
	const keys = new SheetKeys(doc.clientID);
	const workbook = edit.workbook;
	/** Its file has not been in a room yet, which could have told of what is in it. */
	const isNew = !wasShared(workbook);
	requireDefaultView(workbook);
	// Undo leaves the formats: whoever used one first is not the only one whose cells name it now.
	const undoManager = new Y.UndoManager(
		types.filter((type) => type !== shared.styles),
		{ trackedOrigins: new Set([XLSX_EDIT_ORIGIN]), captureTimeout: 0 },
	);
	let disposed = false;
	let settled = false;
	let missingSheet = false;
	let held: ReturnType<typeof holdDeletedSheet>;
	/** Local edits made while writes were blocked; published in full once they are allowed. */
	let unsent = false;
	let unsentCalculation = false;
	/** An edit was sent while its recalculation was paused, so with results from before it. */
	let resultsDue = false;
	let replaying: 'undo' | 'redo' | undefined;
	let undone: UndoneStep | undefined;
	/** The panes of further windows that each undo step moved with its rows and columns. */
	const panes = new WeakMap<UndoneStep, readonly PaneMove[]>();
	let dirty = emptyDirty();
	/** A picture or embedded document was named whose bytes are still on their way. */
	let awaiting = false;
	/** The lists for which the room is read again once what they need has loaded. */
	const readAgain = new Set<KitList>();
	/** The last read of the room failed: what is here can lack anything of it. */
	let unreadable = false;
	/** The room was empty but an earlier writer is present: wait for its workbook, then adopt. */
	let waiting = false;
	const joined = Date.now();
	host.updatePresence({ joined, groups: true });
	/** A writer that joined before this binding (ties broken by client id) and will seed the room. */
	const earlierWriter = (): boolean =>
		host
			.peers()
			.some(
				(peer) =>
					peer.joined !== undefined &&
					peer.role !== 'viewer' &&
					(peer.joined < joined || (peer.joined === joined && peer.clientId < doc.clientID)),
			);

	/** While a view is shown, results on screen can be that view's (see `writeWorkbook`). */
	const inView = (): boolean => workbook.sheets.some((sheet) => sheet.activeNamedView);
	let shownView = false;
	/** What the room shared when it was last read or written. */
	let stamps: ReadonlySet<Stamp> = new Set();
	/** What an older room began to share, and what this peer has of it, until that is published. */
	const began = new Set<Stamp>();
	const ownItems = new Set<unknown>();
	/** Never in the transaction of an edit, which an undo takes back; `bare` just before one. */
	const begin = (bare = false): void => {
		const fits = missingFits(shared, keys, workbook);
		if (fits.length) doc.transact(() => fits.forEach((note) => note()), XLSX_SYNC_ORIGIN);
		const kinds = STAMPS.filter(
			(stamp) =>
				began.has(stamp) ||
				!shares(shared, stamp) ||
				// Here the first change of each setting needs what was there before, or its undo has none.
				(stamp === 'look' && !shared.look.has('whole')),
		);
		if (!kinds.length) return;
		withDefaultViews(workbook, () =>
			doc.transact(
				() =>
					shared.sheets.size
						? beginSharing(shared, keys, workbook, kinds, bare && !began.size)
						: shareAll(shared),
				XLSX_SYNC_ORIGIN,
			),
		);
		began.clear();
		ownItems.clear();
		stamps = new Set(STAMPS.filter((stamp) => shares(shared, stamp)));
	};
	const write = (scope: WriteScope, origin: symbol, results = !inView()): void => {
		// A sorted view moves cells, so its ranges do not name the rows of the shared worksheet.
		const moved =
			scope.kind === 'sheet' && workbook.sheets[scope.sheet]?.activeNamedView?.orders
				? { kind: scope.kind, sheet: scope.sheet }
				: scope;
		const send = (): void => {
			begin(origin === XLSX_EDIT_ORIGIN);
			withDefaultViews(workbook, () =>
				doc.transact(() => writeWorkbook(shared, keys, workbook, moved, results), origin),
			);
		};
		// Whoever waits for the workbook of a new room reads it after the first transaction.
		if (origin === XLSX_SYNC_ORIGIN) doc.transact(send, origin);
		else send();
		undoManager.stopCapturing();
		awaitLists();
	};
	const panesOf = (step: UndoneStep | undefined) => (step && panes.get(step)) ?? [];
	const publishCalculation = (): void => {
		unsentCalculation = inView();
		if (unsentCalculation) return;
		doc.transact(() => writeDeferredCalculation(shared, keys, workbook), XLSX_SYNC_ORIGIN);
	};
	/** The PivotTable an entry of `xlsx:pivots` stands for now. */
	const pivotOf = (key: string): PivotTable | undefined => {
		const cut = key.indexOf('/');
		return keys.ids(key.slice(0, cut), 'pivots').byKey.get(key.slice(cut + 1)) as
			| PivotTable
			| undefined;
	};
	/** The same, unless it was deleted here. */
	const shownPivot = (key: string): PivotTable | undefined => {
		const pivot = pivotOf(key);
		return pivot && workbook.sheets.some((sheet) => sheet.pivotTables?.includes(pivot))
			? pivot
			: undefined;
	};
	const redraw = (
		change: ExternalChange | undefined,
		before: ReadonlyMap<string, PivotTable | undefined>,
		transaction: Y.Transaction | undefined,
	): RedrawResult | undefined => {
		const draw = (edit as unknown as Record<symbol, typeof redrawPivots | undefined>)[
			REDRAW_PIVOTS
		];
		if (!draw) return undefined;
		const merged = mergedPivots({
			shared,
			keys,
			workbook,
			transaction,
			step: undone,
			before,
			change,
		});
		return merged.length || before.size
			? draw(workbook, change, merged, before.size > 0, (index, address) =>
					isEmptyCell(shared, keys, workbook, index, address),
				)
			: undefined;
	};
	const releaseSheet = (): void => {
		held?.history.clear();
		held?.history.destroy();
		held = undefined;
	};
	// Peers can each legally delete a different sheet and together delete the last one.
	// Never seed from a new arrival's workbook or let Undo restore an older copy.
	const ensureVisibleSheet = (transaction?: Y.Transaction): boolean => {
		let missing = missingVisibleSheet(shared);
		const chosen = missing && settled && electedSheet(shared, keys, workbook);
		if (chosen && transaction) held ??= holdDeletedSheet(shared, chosen.key, transaction);
		if (chosen && host.canWrite()) {
			const results = !inView();
			withDefaultViews(workbook, () =>
				doc.transact(() => {
					if (held?.key === chosen.key) held.history.undo();
					restoreVisibleSheet(shared, keys, workbook, chosen, results);
				}, XLSX_SYNC_ORIGIN),
			);
			missing = missingVisibleSheet(shared);
		}
		if (!missing && held) releaseSheet();
		if (missing !== missingSheet) {
			setSheetRecoveryPending(workbook, missing);
			missingSheet = missing;
			dirty.all = true;
		}
		return !missing;
	};
	const apply = (
		all: boolean,
		kind: 'remote' | 'undo' | 'redo' = 'remote',
		transaction?: Y.Transaction,
	): void => {
		if ((all || dirty.all || dirty.list || missingSheet) && !ensureVisibleSheet(transaction))
			return;
		let redrawn: RedrawResult | undefined;
		const { pivots } = shared.parts;
		const before = new Map<string, PivotTable | undefined>();
		for (const key of transaction ? changedKeys(transaction, pivots) : all ? pivots.keys() : [])
			if (key !== null) before.set(key, transaction && shownPivot(key));
		const pending = all ? emptyDirty(true) : dirty;
		pending.adopt = !settled;
		dirty = emptyDirty();
		const leftOut: LeftOutValue[] = [];
		const now = STAMPS.filter((stamp) => shares(shared, stamp));
		if (settled)
			for (const stamp of now)
				if (!stamps.has(stamp)) {
					began.add(stamp);
					holdOwnItems(workbook, stamp, ownItems);
				}
		if (
			!settled &&
			isNew &&
			shares(shared, 'rules') &&
			!shared.parts.rules.size &&
			!shared.meta.has(ALL_RULES)
		) {
			began.add('rules');
			holdOwnItems(workbook, 'rules', ownItems);
		}
		stamps = new Set(now);
		let [begun, isRead] = [false, false];
		const read = (): ExternalChange | undefined => {
			begun = true;
			const change = applyShared(
				shared,
				keys,
				workbook,
				pending,
				undefined,
				(value) => leftOut.push(value),
				ownItems,
			);
			isRead = true;
			try {
				if (kind !== 'remote') movePanes(panesOf(undone), kind === 'undo' ? 'before' : 'after');
				redrawn = redraw(change, before, transaction);
			} catch (error) {
				options.onError?.(error);
			}
			const whole = redrawn ? redrawn.change : change;
			if (whole) whole.kind = kind;
			return whole;
		};
		// A listener can also fail before the read, as a paused calculation ends: once more then.
		for (let tries = 0; !begun && tries < 2; tries++)
			try {
				edit.applyExternal(read);
			} catch (error) {
				options.onError?.(error);
			}
		setUnreadable(!isRead);
		if (!isRead) {
			// The next read is as the first one: nothing of what is here is told to the room before.
			settled = false;
			waiting = true;
			return;
		}
		// An unrelated cell edit says nothing about previously missing media.
		awaiting =
			(awaiting && !pending.all) ||
			leftOut.some(
				({ part, field }) =>
					['pictures', 'shapes', 'objects', 'models'].includes(part) || field === 'picture',
			);
		awaitLists();
		if (leftOut.length) options.onLeftOut?.(leftOut);
		publishRedrawn(redrawn);
		if (host.canWrite()) {
			if (began.size || !settled) begin();
			if (mayRename(pending)) doc.transact(() => noteNames({ shared, keys }), XLSX_SYNC_ORIGIN);
		} else if (began.size) unsent = true;
	};

	const setUnreadable = (now: boolean): void => {
		if (now === unreadable) return;
		unreadable = now;
		setRoomUnread(workbook, now);
		if (now) options.onUnread?.(UNREAD_ROOM);
	};
	/** Once what a list needs has loaded, reads what could not be read and sends what could not be sent. */
	const awaitLists = (): void => {
		for (const part of KIT_LISTS) {
			const loading = readAgain.has(part) ? undefined : drawingShareState.kit?.pending(part);
			if (!loading) continue;
			readAgain.add(part);
			void loading.then((loaded) => {
				readAgain.delete(part);
				// A first read, still to come, reads and sends everything.
				if (disposed || !settled) return;
				if (!loaded) return options.onLeftOut?.([{ part, field: 'entry' }]);
				const entries = sheetEntries(shared.sheets);
				for (const { key } of entries) sheetDirty(dirty, key).unread.add(part);
				apply(false);
				const isHere = workbook.sheets.some((sheet) => {
					const key = keys.find(sheet, entries);
					const known = key !== undefined && keys.ids(key, part).byItem;
					return (
						known && sheet.drawings.some((item) => drawnListOf(item) === part && !known.has(item))
					);
				});
				if (!isHere || !settled) return;
				if (host.canWrite()) write({ kind: 'all' }, XLSX_SYNC_ORIGIN);
				else unsent = true;
			});
		}
	};

	/** Only removals are sent (see `edit/pivot-redraw.ts`); a peer that may not write sends none. */
	const publishRedrawn = (result: RedrawResult | undefined): void => {
		if (!result) return;
		if (result.cleared.size && host.canWrite())
			doc.transact(() => {
				for (const [index, addresses] of result.cleared)
					deleteSharedCells(shared, keys, workbook, index, addresses);
			}, XLSX_SYNC_ORIGIN);
		if (result.mixed.length) options.onMixedPivots?.(result.mixed);
	};

	const settle = (): void => {
		if (disposed) return;
		const preparing = settled ? undefined : drawingShareState.kit?.prepare(workbook);
		if (preparing) {
			void preparing.then(settle).catch((error: unknown) => options.onError?.(error));
			return;
		}
		const recovering = missingSheet;
		if (!ensureVisibleSheet()) {
			waiting = !settled;
			return;
		}
		if (shared.sheets.size === 0) {
			if (!host.canWrite()) return;
			// Synced to an empty room while an earlier writer has not seeded yet (its gate is still
			// closed): seeding now would make that writer adopt this workbook instead of its own.
			waiting = !settled && earlierWriter();
			if (waiting) return;
			write({ kind: 'all' }, XLSX_SYNC_ORIGIN);
		} else if (!settled || recovering) {
			apply(true);
			if (unreadable) return;
		} else if (unsent && host.canWrite()) write({ kind: 'all' }, XLSX_SYNC_ORIGIN);
		else if (host.canWrite()) begin();
		settled = true;
		waiting = false;
		unsent = false;
		if (unsentCalculation && host.canWrite()) publishCalculation();
	};

	const observers = types.map((type, i) => {
		const top = SHARED_TOPS[i] ?? 'sheets';
		const observer = (
			events: Y.YEvent<Y.AbstractType<unknown>>[],
			transaction: Y.Transaction,
		): void => {
			const origin = transaction.origin;
			if (origin === XLSX_EDIT_ORIGIN || origin === XLSX_SYNC_ORIGIN) return;
			collectDirty(dirty, top, events);
		};
		type.observeDeep(observer);
		return () => type.unobserveDeep(observer);
	});
	const onMedia = (_event: Y.YMapEvent<unknown>, { origin }: Y.Transaction): void => {
		if (awaiting && origin !== XLSX_EDIT_ORIGIN && origin !== XLSX_SYNC_ORIGIN) dirty.all = true;
	};
	shared.media.observe(onMedia);
	observers.push(() => shared.media.unobserve(onMedia));
	const afterTransaction = (transaction: Y.Transaction): void => {
		const { origin } = transaction;
		if (disposed) return;
		if (origin === XLSX_EDIT_ORIGIN || origin === XLSX_SYNC_ORIGIN) {
			// Only a file list that overflowed can gain an item from our own deletion
			// or smaller replacement. No other editor needs to change it to make it fit.
			if (!settled || !awaiting) return;
			let retry = false;
			// Embedded documents and 3D models have one limit.
			for (const key of FILE_LISTS.flatMap((list) => [
				...changedKeys(transaction, shared.parts[list]),
			])) {
				if (!key || key.endsWith('@')) continue;
				const sheet = key.split('/')[0]!;
				for (const list of FILE_LISTS) {
					if (!keys.ids(sheet, list).overLimit) continue;
					sheetDirty(dirty, sheet).parts.add(list);
					retry = true;
				}
			}
			if (!retry) return;
		}
		const changed = changedKeys(transaction, shared.parts.pivots);
		// A definition that lost to the one held here changes no value, so nothing is marked.
		if (!isDirty(dirty) && !changed.size) return;
		if (!settled) {
			dirty = emptyDirty(); // Adoption reads the whole room.
			if (waiting && (shared.sheets.size > 0 || shared.meta.has('v'))) settle();
			return;
		}
		const kind = transaction.origin === undoManager ? (replaying ?? 'undo') : 'remote';
		apply(false, kind, transaction);
		if (unreadable) settle();
	};
	doc.on('afterTransaction', afterTransaction);

	let selected: { sheet: number; range: CellRange } | undefined;
	let published = '';
	let ordered = false;
	const publishSelection = (): void => {
		if (!selected) return;
		const key = sheetKey(selected.sheet);
		if (key === undefined) return;
		const [range, ...more] = mapViewRows(workbook.sheets[selected.sheet], selected.range, true).map(
			formatRange,
		);
		const next = JSON.stringify([key, range, more]);
		if (next === published) return;
		published = next;
		ordered ||= !!workbook.sheets[selected.sheet]?.activeNamedView?.orders;
		host.updatePresence({ sheet: key, range: range!, more: more.length ? more : undefined });
	};
	const stopSelection = edit.onChange((change) => {
		// Another order of the rows puts the same selection on other rows of Default.
		if (disposed || !change.structural) return;
		const was = ordered;
		ordered = !!selected && !!workbook.sheets[selected.sheet]?.activeNamedView?.orders;
		if (was || ordered) publishSelection();
	});
	const stopEdits = edit.onChange((change) => {
		if (disposed || change.external || change.viewOnly || !settled || missingSheet) return;
		// Peers calculate for themselves: only the formulas an edit sent need their results again.
		if (change.settledCalculation && !resultsDue) return;
		trimPivotFills(workbook);
		if (edit.calculation?.progress()) resultsDue ||= sendsResults(workbook, change);
		else if (change.settledCalculation) resultsDue = false;
		if (change.deferredCalculation || change.settledCalculation) {
			if (host.canWrite()) publishCalculation();
			else unsentCalculation = true;
			return;
		}
		if (!host.canWrite()) {
			unsent = true;
			return;
		}
		const last = undoManager.undoStack.at(-1);
		const leaving = shownView;
		shownView = inView();
		if (change.kind === 'view' && change.structural && (leaving || shownView)) {
			// Showing or leaving a view changes no cell, so its results are never an edit to undo.
			write(scopeOf(change), XLSX_EDIT_ORIGIN, false);
			publishCalculation();
		} else write(scopeOf(change), XLSX_EDIT_ORIGIN);
		const moves = movedPanes.get(change);
		const step = undoManager.undoStack.at(-1);
		if (moves && step && step !== last) panes.set(step, moves);
	});
	const stopReady = host.on('ready', settle);
	const stopSynced = host.on('synced', (synced) => {
		if (synced && !host.canWrite()) settle();
	});
	// The earlier writer left before seeding: this binding seeds after all.
	const stopPeers = host.on('peers', () => {
		if (waiting && !settled) settle();
	});
	const releaseView = bindSharedView(workbook);
	const dispose = () => {
		if (disposed) return;
		disposed = true;
		releaseSheet();
		if (missingSheet) setSheetRecoveryPending(workbook, false);
		setUnreadable(false);
		releaseView();
		for (const stop of observers) stop();
		doc.off('afterTransaction', afterTransaction);
		stopEdits();
		stopSelection();
		stopReady();
		stopSynced();
		stopPeers();
		undoManager.destroy();
	};
	try {
		if (host.synced || host.canWrite()) settle();
	} catch (error) {
		dispose();
		throw error;
	}

	const replay = (kind: 'undo' | 'redo'): boolean => {
		const from = kind === 'undo' ? 'undoStack' : 'redoStack';
		const stack = undoManager[from];
		if (disposed || missingSheet || unreadable || !stack.length) return false;
		const other = kind === 'undo' ? undoManager.redoStack : undoManager.undoStack;
		const last = other.at(-1);
		replaying = kind;
		const popped = ({ stackItem }: { stackItem: UndoneStep }): void => {
			undone = stackItem;
		};
		undoManager.on('stack-item-popped', popped);
		// Yjs goes on to the edit before when nothing is left of one to take back.
		undoManager[from] = stack.splice(-1);
		try {
			// One transaction with the undo, which the undo manager then records as its reverse step.
			doc.transact((transaction) => {
				if (kind === 'undo') undoManager.undo();
				else undoManager.redo();
				if (undone) {
					restoreUndone(transaction, undone);
					restoreDeletedSheetNames(shared.sheets, transaction, undone);
				}
				undoManager[kind === 'undo' ? 'undoing' : 'redoing'] = true;
			}, undoManager);
			const reverse = other.at(-1);
			if (reverse && reverse !== last) panes.set(reverse, panesOf(undone));
		} finally {
			undoManager[from] = [...stack, ...undoManager[from]];
			undoManager.undoing = false;
			undoManager.redoing = false;
			undoManager.off('stack-item-popped', popped);
			replaying = undefined;
			undone = undefined;
		}
		return true;
	};
	const sheetKey = (index: number): string | undefined => {
		const sheet = workbook.sheets[index];
		return sheet && keys.find(sheet, sheetEntries(shared.sheets));
	};
	const sheetIndex = (key: string): number | undefined => {
		const entries = sheetEntries(shared.sheets);
		const index = workbook.sheets.findIndex((sheet) => keys.find(sheet, entries) === key);
		return index >= 0 ? index : undefined;
	};

	return {
		undo: () => replay('undo'),
		redo: () => replay('redo'),
		canUndo: () => !missingSheet && !unreadable && undoManager.undoStack.length > 0,
		canRedo: () => !missingSheet && !unreadable && undoManager.redoStack.length > 0,
		setSelection: (sheet, range) => {
			selected = { sheet, range };
			published = '';
			publishSelection();
		},
		remoteSelections: () => resolveSelections(host.peers(), sheetIndex, workbook),
		sheetKey,
		sheetIndex,
		canGroup: (sheet, drawings) => {
			const key = sheetKey(sheet);
			const list = workbook.sheets[sheet]?.drawings;
			return (
				key !== undefined &&
				!!drawingShareState.kit?.canGroup(
					drawings.map((index) => list?.[index]),
					host.peers(),
					(part) => keys.ids(key, part),
				)
			);
		},
		dispose,
	};
}
