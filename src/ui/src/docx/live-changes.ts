// Live changes of the open file, for a storage that has them (`DocumentStorage.live`): the part that
// is always there. What shows the changes of others and saves by itself (`live/session.ts`) loads
// with the first such file.
import type { DocumentStorage, DocumentStoredVersion } from 'ooxml-core/embedding';
import { HostStorage, isSameStorage } from '../files/host-storage';
import type { EditorCore } from './editor-core';
import type { LiveSession } from './live/session';

/** What live changes need of the element. */
export interface LiveElement {
	/** The bytes a File > Save writes. */
	save(): Promise<Uint8Array>;
	/** The same, for a copy: nothing is said of what it leaves out. */
	snapshot(): Promise<Uint8Array>;
	/** Shows a version in place of the open content, unsaved or not. */
	replace(bytes: Uint8Array, state: 'saved' | 'dirty'): Promise<void>;
	limits(): object | undefined;
}

export class LiveChanges {
	/** Counts the user's edits, those outside the body too. */
	edits = 0;
	/** Edits are not in the storage, whatever a host or a download made of the unsaved state. */
	isUnstored = false;
	/** The user picked the open file from this device: the host's storage has another one. */
	isPicked = false;
	readonly #host = new HostStorage();
	#isEnabled = true;
	#session: LiveSession | undefined;
	#following: { storage: DocumentStorage; file: number } | undefined;

	constructor(
		private readonly core: EditorCore,
		readonly element: LiveElement,
	) {}

	get isEnabled(): boolean {
		return this.#isEnabled;
	}

	/** The storage to follow, if the open document is the file it holds. */
	#wanted(): DocumentStorage | undefined {
		const { core } = this;
		const isOutside = this.isPicked || !this.#host.has(core.storage);
		const storage = core.cloudFile?.storage ?? (isOutside ? undefined : core.storage);
		const { loaded, room } = core;
		const isShared = core.collab.active || room.busy || !!room.wanted;
		// A restored copy may be older than the file: only the user's own save puts it there.
		if (core.recovery?.isRestored) return undefined;
		// Another format or a password is lost when versions are combined.
		if (!loaded || loaded.requiresConversionCopy || loaded.binarySource || loaded.encryptedSource)
			return undefined;
		const { chrome } = core.shell;
		if (!storage?.live || isShared || !chrome || chrome.startedNew) return undefined;
		return core.element.isConnected && core.view ? storage : undefined;
	}

	/** Starts or stops as the open document asks for. */
	sync(): void {
		const { core } = this;
		this.#host.set(core.storage, () => core.loading);
		const storage = this.#wanted();
		const file = core.openedFile;
		const now = this.#following;
		if (storage && now?.file === file && isSameStorage(now.storage, storage)) {
			// The host may have made a new object for it, with a `save` of its own.
			now.storage = storage;
			return;
		}
		this.stop();
		if (!storage) return;
		const following = (this.#following = { storage, file });
		void import('./live/session').then(
			({ LiveSession }) => {
				if (this.#following === following)
					this.#session = new LiveSession(this.core, this, following);
			},
			() => {
				// Without the module the file is saved as ever; the next one asks for it again.
				if (this.#following === following) this.#following = undefined;
			},
		);
	}

	stop(): void {
		this.#following = undefined;
		this.#session?.stop();
		this.#session = undefined;
	}

	/** Another document takes the place of the open one. */
	closed(): void {
		this.stop();
		this.isUnstored = this.isPicked = false;
		this.#isEnabled = true;
		this.#host.opened(this.core.storage);
	}

	/** Another file did not open: the document of before stays. */
	kept(): void {
		this.#host.kept();
		this.sync();
	}

	edited(): void {
		this.edits++;
		this.isUnstored = true;
		this.#session?.edited();
	}

	/** `storage` has the document now, but for edits made meanwhile. */
	stored(isEdited: boolean, storage: DocumentStorage): void {
		this.isUnstored = isEdited;
		this.isPicked = false;
		// Not what the host set since: that is the storage of its next file.
		this.#host.opened(storage);
		this.#session?.saved();
		this.sync();
	}

	setEnabled(isEnabled: boolean): void {
		this.#isEnabled = isEnabled;
		this.#session?.setEnabled(isEnabled);
	}

	/** Shows what a save stored. False when live changes are not on. */
	async showStored(version: DocumentStoredVersion): Promise<boolean> {
		if (!this.#session) return false;
		await this.#session.show({ bytes: version.bytes, hasUnsaved: false }, 'asked');
		return true;
	}

	/** The save state or the language changed. */
	refresh(): void {
		this.#session?.refresh();
	}
}
