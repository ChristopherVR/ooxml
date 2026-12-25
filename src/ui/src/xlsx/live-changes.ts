// The start-up half of live changes: notices when the open workbook comes from a storage that tells
// what others store, and loads `live-session.ts` for it. Without such a storage nothing more runs.
import type { DocumentStorage, DocumentStoredVersion } from 'ooxml-core/embedding';
import type { OfficeTitleBarAutosave, OfficeTitleBarTone } from '../chrome/title-bar-types';
import { HostStorage, isSameStorage } from '../files/host-storage';
import type { EditorCore } from './editor-core';
import { isUnsavedNew } from './file-commands';

/** What the title bar shows while the workbook is live. */
export interface LiveView {
	autosave: OfficeTitleBarAutosave;
	/** In place of "Saved"; absent while AutoSave is off. */
	status?: string;
	tone: OfficeTitleBarTone;
}

export interface LiveSession {
	readonly view: LiveView;
	/** The save the editor makes by itself now, if any; never rejects. */
	readonly saving: Promise<void> | undefined;
	/** Something in the editor changed: maybe the workbook. */
	changed(): void;
	/** A save the user asked for succeeded. */
	saved(): void;
	setEnabled(isEnabled: boolean): void;
	/** Shows what a save stored, with the edits of others, as a change made by them. */
	show(version: DocumentStoredVersion): Promise<void>;
	stop(): void;
}

export class XlsxLiveChanges {
	/** The user picked the open file from this device: the host's storage has another one. */
	isPicked = false;
	readonly host = new HostStorage();
	#storage: DocumentStorage | undefined;
	#file = 0;
	#isEnabled = true;
	#start = 0;
	/** Undefined without live changes, and while they load. */
	session: LiveSession | undefined;

	constructor(private readonly core: EditorCore) {}

	/** The storage to follow for the workbook as it is now. */
	#followed(): DocumentStorage | undefined {
		const { core } = this;
		const isOutside = this.isPicked || !this.host.has(core.storage);
		const storage = core.fileStorage ?? (isOutside ? undefined : core.storage);
		const { workbook, collab } = core;
		if (!storage?.live || !workbook || !core.host.isConnected) return undefined;
		// A file that is read may yet turn out to be none; showing one ends the live changes.
		if (core.loading) return this.#storage;
		// A room owns the content, and another reader could not open what a password protects.
		const isShared = collab.busy || !!collab.wanted;
		const isEncrypted = core.openedEncrypted || core.savePassword !== undefined;
		// A restored copy may be older than the file: only the user's own save puts it there.
		return core.recovery?.isRestored ||
			isShared ||
			isEncrypted ||
			core.startedNew ||
			isUnsavedNew(workbook)
			? undefined
			: storage;
	}

	/** Runs with every refresh of the editor, so it only compares. */
	sync(): void {
		const { core } = this;
		const { fileGeneration } = core;
		const isNew = fileGeneration !== this.#file;
		if (isNew) this.host.opened(core.storage);
		else this.host.set(core.storage);
		const storage = this.#followed();
		if (isNew) {
			this.#file = fileGeneration;
			this.#isEnabled = true;
		} else if (isSameStorage(storage, this.#storage)) {
			// The host may have made a new object for it, with a `save` of its own.
			this.#storage = storage;
			return this.session?.changed();
		}
		this.#follow(storage);
	}

	#follow(storage: DocumentStorage | undefined): void {
		const start = ++this.#start;
		this.session?.stop();
		this.session = undefined;
		this.#storage = storage;
		if (!storage) return;
		import('./live-session').then(
			({ startLiveSession }) => {
				if (start !== this.#start) return;
				this.session = startLiveSession(this.core, () => this.#storage ?? storage, this.#isEnabled);
				this.core.requestRender();
			},
			// Without the module the workbook is saved as always.
			() => {},
		);
	}

	/** After a save the user asked for; `isMoved` when the workbook is another file in `storage` now. */
	saved(isMoved: boolean, storage: DocumentStorage): void {
		const before = this.#storage;
		// The storage has the workbook now, wherever it came from.
		this.isPicked = false;
		// Not what the host set since: that is the storage of its next file.
		this.host.stored(storage);
		this.sync();
		if (isMoved && before && isSameStorage(before, this.#storage)) this.#follow(this.#storage);
		else this.session?.saved();
	}

	setEnabled(isEnabled: boolean): void {
		// It is meant for the workbook that is open now, even when nothing followed it yet.
		this.sync();
		this.#isEnabled = isEnabled;
		this.session?.setEnabled(isEnabled);
	}
}
