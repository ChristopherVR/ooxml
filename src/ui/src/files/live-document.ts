// Live changes of a stored document, the same for every editor: shows what others store while the
// document is open and saves the user's own edits by itself. Loads on demand, only for a storage
// that has `live`. The editor decides how to show a version; this decides when.
import {
	isStorageLocked,
	storageConflictOf,
	type DocumentLiveConnection,
	type DocumentLiveSource,
	type DocumentLiveVersion,
	type StorageMerger,
} from 'ooxml-core/embedding';

export interface LiveDocumentHost {
	live: DocumentLiveSource;
	/** The editor's own merger, as for a save. */
	merge: StorageMerger;
	/** The document has edits that are not stored. */
	isDirty(): boolean;
	/**
	 * Nothing may be replaced or saved now: text is being composed or typed in place, something is
	 * dragged, a dialog is open, a save or a load is running.
	 */
	isBusy(): boolean;
	/** Whether the document may be saved by itself: not read-only, no new or converted file. */
	canSave(): boolean;
	/** A value that changes with every edit and every load, to notice one made meanwhile. */
	revision(): unknown;
	/** The document as a save would write it now. Must not change its unsaved state. */
	snapshot(): Promise<Uint8Array>;
	/**
	 * Shows the version as a change made by others: the selection, the scroll position and the undo
	 * steps of the user stay as far as they can, and no undo takes back what others wrote. The
	 * document is unsaved afterwards exactly when `version.hasUnsaved`. Must check in the same task
	 * that shows it that nothing was edited meanwhile, and reject with the document as it was if not.
	 */
	show(version: DocumentLiveVersion): Promise<void>;
	/** File > Save without questions: rejects with the storage's error, a conflict included. */
	save(): Promise<void>;
	changed(status: LiveStatus): void;
}

export type LiveState =
	/** Everything is stored and shown, as far as is known. */
	| 'live'
	/** Edits wait for a pause in typing. */
	| 'pending'
	| 'receiving'
	| 'saving'
	/** The file is locked, as while Office has it open: edits are kept and saved later. */
	| 'locked'
	/** Both changed the same place: File > Save asks which version to take. */
	| 'conflict'
	/** The storage cannot be reached, or a save failed: it is tried again. */
	| 'offline'
	/** The user or the host turned it off for this document. */
	| 'off';

export interface LiveStatus {
	readonly state: LiveState;
	readonly connection: DocumentLiveConnection;
	/** How many versions by others were shown since the document was opened. */
	readonly received: number;
}

export interface LiveDocument {
	/** The user edited the document. */
	edited(): void;
	/** A save the user asked for succeeded, so nothing is in conflict any more. */
	saved(): void;
	/** AutoSave: off stops receiving as well as saving. */
	setEnabled(isEnabled: boolean): void;
	readonly status: LiveStatus;
	/** The document was closed or another one opened. */
	stop(): void;
}

/** After the last edit, before the document may be changed by others. */
const PAUSE_MS = 800;
/** After the last edit, before it is saved. */
const SAVE_MS = 2_000;
/** While editing goes on without a pause. */
const MAX_UNSAVED_MS = 15_000;
/** Between two tries while the editor is busy. */
const BUSY_MS = 400;
/** After an edit that may have settled a conflict. */
const CONFLICT_MS = 10_000;
const RETRY_MS = 5_000;
const MAX_RETRY_MS = 120_000;

/** Waits longer after each failure in a row. */
class BackOff {
	#failures = 0;
	/** Nothing is asked before then. */
	until = 0;
	failed(): void {
		this.until = Date.now() + Math.min(MAX_RETRY_MS, RETRY_MS * 2 ** Math.min(this.#failures, 8));
		this.#failures += 1;
	}
	reset(): void {
		this.#failures = 0;
		this.until = 0;
	}
	get isFailing(): boolean {
		return this.#failures > 0;
	}
}

/** The editor could not take the version now. Nothing was lost: it is asked for again. */
const LATER = Symbol('later');

export function createLiveDocument(host: LiveDocumentHost): LiveDocument {
	let status: LiveStatus = { state: 'live', connection: 'poll', received: 0 };
	let isEnabled = true;
	let isStopped = false;
	let isRunning = false;
	/** There is, or may be, a newer version that is not shown. */
	let hasNews = false;
	let hasConflict = false;
	let isLocked = false;
	let lastEdit = 0;
	/** Of the edits that are not stored. */
	let firstEdit = 0;
	/** What was stored last, so a document that stays unsaved is not stored over and over. */
	let stored: { revision: unknown } | undefined;
	const receiving = new BackOff();
	const saving = new BackOff();
	let timer: ReturnType<typeof setTimeout> | undefined;
	let unwatch: (() => void) | undefined;

	const update = (next: Partial<LiveStatus>) => {
		const merged = { ...status, ...next };
		if (
			merged.state === status.state &&
			merged.connection === status.connection &&
			merged.received === status.received
		)
			return;
		status = merged;
		if (!isStopped) host.changed(status);
	};
	const wantsSave = () =>
		!hasConflict &&
		host.isDirty() &&
		host.canSave() &&
		!(stored && stored.revision === host.revision());
	/** The state while no request runs. */
	const resting = (): LiveState => {
		if (!isEnabled) return 'off';
		if (hasConflict) return 'conflict';
		if (isLocked) return 'locked';
		if (receiving.isFailing || saving.isFailing || status.connection === 'offline')
			return 'offline';
		return wantsSave() ? 'pending' : 'live';
	};

	/** Arms the timer for whatever is due next, or rests. */
	function plan(least = 0): void {
		if (isStopped || isRunning) return;
		clearTimeout(timer);
		update({ state: resting() });
		if (!isEnabled) return;
		const now = Date.now();
		const due: number[] = [];
		if (hasNews) due.push(Math.max(lastEdit + PAUSE_MS, receiving.until));
		if (wantsSave()) {
			firstEdit ||= now;
			due.push(Math.max(Math.min(lastEdit + SAVE_MS, firstEdit + MAX_UNSAVED_MS), saving.until));
		}
		if (due.length) timer = setTimeout(() => void run(), Math.max(least, Math.min(...due) - now));
	}

	async function run(): Promise<void> {
		if (isRunning || isStopped || !isEnabled) return;
		if (host.isBusy()) return plan(BUSY_MS);
		const now = Date.now();
		// Receiving comes first: a save then has less to combine.
		const isReceiving = hasNews && receiving.until <= now;
		if (!isReceiving && !(wantsSave() && saving.until <= now)) return plan(BUSY_MS);
		isRunning = true;
		let least = 0;
		try {
			if (isReceiving) {
				if ((await receive()) === LATER) least = BUSY_MS;
				receiving.reset();
				// Still locked for saving, if that was refused.
				isLocked &&= saving.isFailing;
			} else {
				await store();
				saving.reset();
				isLocked = false;
			}
		} catch (error) {
			failed(error, isReceiving ? receiving : saving);
		} finally {
			isRunning = false;
		}
		plan(least);
	}

	async function receive(): Promise<typeof LATER | undefined> {
		if (!hasConflict) update({ state: 'receiving' });
		const revision = host.revision();
		const cannotTakeIt = () =>
			isStopped || !isEnabled || host.revision() !== revision || host.isBusy();
		const bytes = host.isDirty() ? await host.snapshot() : undefined;
		if (cannotTakeIt()) return LATER;
		// A version stored from here on is told again.
		hasNews = false;
		try {
			const version = await host.live.pull(bytes, { merge: host.merge });
			hasConflict = false;
			if (!version) return undefined;
			if (cannotTakeIt()) {
				hasNews = true;
				return LATER;
			}
			await host.show(version);
			version.shown();
			update({ received: status.received + 1 });
			return undefined;
		} catch (error) {
			hasNews = true;
			if (!storageConflictOf(error) && cannotTakeIt()) return LATER;
			throw error;
		}
	}

	async function store(): Promise<void> {
		update({ state: 'saving' });
		const revision = host.revision();
		firstEdit = 0;
		await host.save();
		stored = { revision };
	}

	function failed(error: unknown, backOff: BackOff): void {
		if (storageConflictOf(error)) {
			// The same versions would only conflict again: a newer one, an edit or File > Save goes on.
			hasConflict = true;
			hasNews = false;
			backOff.reset();
			return;
		}
		isLocked = isStorageLocked(error);
		backOff.failed();
	}

	function follow(): void {
		unwatch = host.live.watch((event) => {
			if (event.type === 'changed') hasNews = true;
			else {
				if (status.connection === 'offline' && event.connection !== 'offline') {
					receiving.reset();
					if (!isLocked) saving.reset();
				}
				update({ connection: event.connection });
			}
			plan();
		});
	}

	follow();
	plan();
	return {
		edited() {
			lastEdit = Date.now();
			firstEdit ||= lastEdit;
			if (hasConflict && !hasNews) {
				// An undo, say, may have settled it.
				hasNews = true;
				receiving.until = lastEdit + CONFLICT_MS;
			}
			plan();
		},
		saved() {
			hasConflict = false;
			isLocked = false;
			firstEdit = 0;
			receiving.reset();
			saving.reset();
			plan();
		},
		setEnabled(value) {
			if (isStopped || value === isEnabled) return;
			isEnabled = value;
			unwatch?.();
			unwatch = undefined;
			if (value) {
				// Anything may have been stored in the meantime.
				hasNews = true;
				follow();
			}
			plan();
		},
		get status() {
			return status;
		},
		stop() {
			isStopped = true;
			clearTimeout(timer);
			unwatch?.();
		},
	};
}
