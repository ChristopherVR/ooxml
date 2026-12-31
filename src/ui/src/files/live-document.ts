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
	/**
	 * What others store is kept back for longer, as during a slide show: nothing is shown and nothing
	 * is saved until this ends, or until {@link LiveDocument.updateNow} lets one version through.
	 */
	isHeld?(): boolean;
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
	 * May resolve with false when the version says nothing new: it is then not told as an update.
	 * `isAsked`: the user asked for it with {@link LiveDocument.updateNow}.
	 */
	show(version: DocumentLiveVersion, isAsked: boolean): Promise<boolean | void>;
	/**
	 * File > Save without questions: rejects with the storage's error, a conflict included. Resolves
	 * with true when it also showed what others stored, which the storage combined with the edits.
	 */
	save(): Promise<boolean | void>;
	changed(status: LiveStatus): void;
}

export type LiveState =
	/** Everything is stored and shown, as far as is known. Never while the document is unsaved. */
	| 'live'
	/** Edits wait for a pause in typing, or for File > Save where only the user can save. */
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
	/**
	 * Others stored a newer version and it is kept back, as during a slide show. `state` does not tell
	 * this. Always false in an editor that never holds versions back.
	 */
	readonly waiting: boolean;
}

export interface LiveDocument {
	/** The user edited the document. */
	edited(): void;
	/** A save the user asked for succeeded, so nothing is in conflict any more. */
	saved(): void;
	/**
	 * The unsaved state changed in another way: the host stored the document and said so, or the
	 * user took back all edits.
	 */
	refresh(): void;
	/** Shows the version that is waiting now, although the editor holds versions back. */
	updateNow(): void;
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
/** The same, once several versions came too late for a user who types on. */
const MAX_BUSY_MS = 10_000;
/** After an edit that may have settled a conflict. */
const CONFLICT_MS = 10_000;
const RETRY_MS = 5_000;
const MAX_RETRY_MS = 120_000;

/** Longer than this no storage is left alone, whatever it asked for. */
const MAX_QUIET_MS = 3_600_000;

/** Waits longer after each failure in a row. */
class BackOff {
	#tries = 0;
	/** The storage failed, rather than the editor or the host having no time. */
	isFailing = false;
	/** Nothing is asked before then. */
	until = 0;
	failed(): void {
		this.later(RETRY_MS, MAX_RETRY_MS);
		this.isFailing = true;
	}
	later(first: number, longest: number): void {
		this.until = Date.now() + Math.min(longest, first * 2 ** Math.min(this.#tries, 9));
		this.#tries += 1;
		this.isFailing = false;
	}
	reset(): void {
		this.#tries = 0;
		this.isFailing = false;
		this.until = 0;
	}
	/** The last try did not work out. */
	get isLate(): boolean {
		return this.#tries > 0;
	}
}

/** How long the storage asked to be left alone (`Retry-After`), as far as an error says so. */
function quietMs(error: unknown): number {
	const wait = Number((error as { retryAfterMs?: unknown } | null)?.retryAfterMs);
	return wait > 0 ? Math.min(wait, MAX_QUIET_MS) : 0;
}
/** The host cannot do it now, for a reason of its own that is not worth telling. */
const isNotNow = (error: unknown) => (error as { code?: unknown } | null)?.code === 'busy';

/** The editor could not take the version now. Nothing was lost: it is asked for again. */
const LATER = Symbol('later');

export function createLiveDocument(host: LiveDocumentHost): LiveDocument {
	let status: LiveStatus = { state: 'live', connection: 'poll', received: 0, waiting: false };
	let isEnabled = true;
	let isStopped = false;
	let isRunning = false;
	/** There is, or may be, a newer version that is not shown. */
	let hasNews = false;
	/** The storage said so, or the version was here already: it is not only possible. */
	let isNewer = false;
	/** The user asked for it in spite of the hold. */
	let isAsked = false;
	let hasConflict = false;
	let isLocked = false;
	let lastEdit = 0;
	/** Of the edits that are not stored. */
	let firstEdit = 0;
	/** What was stored last, so a document that stays unsaved is not stored over and over. */
	let stored: { revision: unknown } | undefined;
	const receiving = new BackOff();
	const saving = new BackOff();
	/** The storage asked to be left alone until then. */
	let quietUntil = 0;
	let timer: ReturnType<typeof setTimeout> | undefined;
	let unwatch: (() => void) | undefined;

	const isHeld = () => host.isHeld?.() ?? false;
	const update = (next: Partial<LiveStatus>) => {
		const merged = { ...status, waiting: isNewer && hasNews && isEnabled && isHeld(), ...next };
		// An edit can come before anything else here hears of it.
		if (merged.state === 'live' && host.isDirty()) merged.state = 'pending';
		if (
			merged.state === status.state &&
			merged.connection === status.connection &&
			merged.received === status.received &&
			merged.waiting === status.waiting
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
		return host.isDirty() ? 'pending' : 'live';
	};

	/** When the next version may be asked for, and when the edits may be saved. */
	const receiveAt = () =>
		hasNews ? Math.max(lastEdit + PAUSE_MS, receiving.until, quietUntil) : Infinity;
	const saveAt = () => {
		if (!wantsSave()) return Infinity;
		firstEdit ||= Date.now();
		const wanted = Math.min(lastEdit + SAVE_MS, firstEdit + MAX_UNSAVED_MS);
		return Math.max(wanted, saving.until, quietUntil);
	};

	/** Arms the timer for whatever is due next, or rests. */
	function plan(least = 0): void {
		if (isStopped || isRunning) return;
		clearTimeout(timer);
		if (!host.isDirty()) {
			// Nothing is left that could not be saved.
			firstEdit = 0;
			isLocked &&= receiving.isFailing;
			saving.reset();
		}
		update({ state: resting() });
		if (!isEnabled) return;
		const due = Math.min(receiveAt(), saveAt());
		if (due < Infinity) timer = setTimeout(() => void run(), Math.max(least, due - Date.now()));
	}

	async function run(): Promise<void> {
		if (isRunning || isStopped || !isEnabled) return;
		if (host.isBusy()) return plan(BUSY_MS);
		const isKept = isHeld();
		if (isKept && !isAsked) {
			// Nobody typed on: the version that waited is due as soon as the hold ends.
			if (!receiving.isFailing) receiving.reset();
			return plan(BUSY_MS);
		}
		const now = Date.now();
		// A save during a hold could store what waits, too, and nobody would see it.
		const isSaveDue = !isKept && saveAt() <= now;
		// Receiving comes first: a save then has less to combine. But for somebody who types on, each
		// version comes too late, and the edits must not wait for that.
		const isReceiving =
			receiveAt() <= now &&
			!(isSaveDue && !saving.isFailing && (receiving.isLate || firstEdit + MAX_UNSAVED_MS <= now));
		if (!isReceiving && !isSaveDue) return plan(BUSY_MS);
		isRunning = true;
		try {
			if (!isReceiving) {
				await store();
				saving.reset();
				isLocked = false;
			} else if ((await receive()) === LATER) receiving.later(BUSY_MS, MAX_BUSY_MS);
			else {
				receiving.reset();
				// Still locked for saving, if that was refused.
				isLocked &&= saving.isFailing;
			}
		} catch (error) {
			failed(error, isReceiving ? receiving : saving);
		} finally {
			isRunning = false;
		}
		plan();
	}

	async function receive(): Promise<typeof LATER | undefined> {
		if (!hasConflict) update({ state: 'receiving' });
		const revision = host.revision();
		const cannotTakeIt = () =>
			isStopped ||
			!isEnabled ||
			host.revision() !== revision ||
			host.isBusy() ||
			(isHeld() && !isAsked);
		const bytes = host.isDirty() ? await host.snapshot() : undefined;
		if (cannotTakeIt()) return LATER;
		// A version stored from here on is told again.
		hasNews = false;
		let version: DocumentLiveVersion | undefined;
		try {
			version = await host.live.pull(bytes, { merge: host.merge });
		} catch (error) {
			hasNews = true;
			throw error;
		}
		hasConflict = false;
		if (!version) {
			settled();
			return undefined;
		}
		isNewer = true;
		if (cannotTakeIt()) {
			hasNews = true;
			return LATER;
		}
		let isNew: boolean;
		try {
			isNew = (await host.show(version, isAsked)) !== false;
		} catch (error) {
			hasNews = true;
			if (cannotTakeIt()) return LATER;
			// It was asked for and cannot be shown: the hold goes on.
			isAsked = false;
			throw error;
		}
		version.shown();
		settled();
		if (isNew) update({ received: status.received + 1 });
		return undefined;
	}

	/** Everything known is shown, unless more was stored meanwhile. */
	function settled(): void {
		isNewer = hasNews;
		isAsked = false;
	}

	async function store(): Promise<void> {
		update({ state: 'saving' });
		const revision = host.revision();
		const oldest = firstEdit;
		firstEdit = 0;
		let isNew: boolean;
		try {
			isNew = (await host.save()) === true;
		} catch (error) {
			firstEdit = oldest;
			throw error;
		}
		stored = { revision };
		// Theirs came with the save, so no version of its own follows that would tell.
		if (isNew) update({ received: status.received + 1 });
	}

	function failed(error: unknown, backOff: BackOff): void {
		if (storageConflictOf(error)) {
			// The same versions would only conflict again: a newer one, an edit or File > Save goes on.
			hasConflict = true;
			hasNews = false;
			settled();
			backOff.reset();
			return;
		}
		if (isNotNow(error)) return backOff.later(BUSY_MS, MAX_RETRY_MS);
		quietUntil = Math.max(quietUntil, Date.now() + quietMs(error));
		isLocked = isStorageLocked(error);
		backOff.failed();
	}

	function follow(): void {
		unwatch = host.live.watch((event) => {
			if (event.type === 'changed') hasNews = isNewer = true;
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
			quietUntil = 0;
			receiving.reset();
			saving.reset();
			plan();
		},
		refresh() {
			// What was in conflict is stored, or given up: the next answer of the storage tells.
			if (hasConflict && !host.isDirty()) hasNews = true;
			plan();
		},
		updateNow() {
			if (!status.waiting) return;
			isAsked = true;
			receiving.reset();
			plan();
		},
		setEnabled(value) {
			if (isStopped || value === isEnabled) return;
			isEnabled = value;
			isAsked = false;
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
