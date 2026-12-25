// The live changes of one open file: joins the shared logic that decides when (`live-document.ts`)
// to this editor.
import type { DocumentStorage } from 'ooxml-core/embedding';
import { loadDocument } from 'ooxml-core/docx/load';
import { createLiveDocument, type LiveDocument, type LiveStatus } from '../../files/live-document';
import { mergeWordFiles } from '../editor-chrome';
import type { EditorCore } from '../editor-core';
import { emit } from '../events';
import type { LiveChanges } from '../live-changes';
import { Attention } from './busy';
import { canSaveQuietly, saveQuietly } from './save';
import { showVersion, type ShownVersion } from './show';
import { LiveStatusView } from './status-view';

export class LiveSession {
	readonly #attention: Attention;
	readonly #view: LiveStatusView;
	readonly #document: LiveDocument;
	/** The bytes made last, and of what: showing a version needs them again. */
	#snapshot: { revision: string; bytes: Uint8Array } | undefined;
	#isStopped = false;
	#told: LiveStatus | undefined;

	constructor(
		private readonly core: EditorCore,
		private readonly live: LiveChanges,
		/** Its `storage` may be replaced by another object for the same file. */
		file: { storage: DocumentStorage },
	) {
		const { storage } = file;
		this.#attention = new Attention(core);
		this.#view = new LiveStatusView(core, storage.label);
		this.#document = createLiveDocument({
			live: storage.live!,
			merge: mergeWordFiles,
			isDirty: () => this.#isDirty,
			isBusy: () => this.#attention.isBusy,
			canSave: () => canSaveQuietly(core),
			revision: () => this.#revision,
			snapshot: () => this.#mine(),
			show: (version) => this.show(version, 'arrived'),
			save: () => saveQuietly(core, live, file.storage, (version) => this.show(version, 'stored')),
			changed: (status) => this.#changed(status),
		});
		if (this.#isDirty) this.#document.edited();
		if (!live.isEnabled) this.#document.setEnabled(false);
		this.#changed(this.#document.status);
	}

	get #isDirty(): boolean {
		return this.live.isUnstored || this.core.dirtyState.dirty;
	}

	get #revision(): string {
		const { loadGeneration, fileGeneration, revision } = this.core;
		return [loadGeneration, fileGeneration, revision, this.live.edits].join();
	}

	async #mine(): Promise<Uint8Array> {
		const revision = this.#revision;
		if (this.#snapshot?.revision === revision) return this.#snapshot.bytes;
		const bytes = await this.live.element.snapshot();
		if (revision === this.#revision) this.#snapshot = { revision, bytes };
		return bytes;
	}

	/**
	 * How it came: from others, with a save by itself (`stored`), or with the user's own (`asked`),
	 * where an open menu or page does not hold it up. False when the version says nothing new.
	 */
	async show(version: ShownVersion, by: 'arrived' | 'stored' | 'asked'): Promise<boolean> {
		const revision = this.#revision;
		const shown = await showVersion({
			core: this.core,
			version,
			mine: () => this.#mine(),
			read: (bytes) => loadDocument(bytes, { limits: this.live.element.limits() ?? {} }),
			check: () => {
				const { isBlocking, isInterrupting } = this.#attention;
				if (
					this.#isStopped ||
					revision !== this.#revision ||
					(by === 'asked' ? isBlocking : isInterrupting) ||
					// The bytes of that save do not have what arrived, and would replace it in the file.
					(by === 'arrived' && this.core.shell.chrome?.saving)
				)
					throw new Error('The document changed while a new version of it was read.');
			},
			replace: () =>
				this.live.element.replace(version.bytes, version.hasUnsaved ? 'dirty' : 'saved'),
		});
		this.#snapshot = undefined;
		this.live.isUnstored = version.hasUnsaved;
		if (shown === 'unchanged') return false;
		this.#view.announce();
		return true;
	}

	#changed(status: LiveStatus): void {
		if (this.#isStopped || status === this.#told) return;
		this.#told = status;
		this.#view.update(status);
		emit(this.core.element, 'live-status', status);
	}

	edited(): void {
		this.#document.edited();
	}

	saved(): void {
		this.#document.saved();
	}

	setEnabled(isEnabled: boolean): void {
		this.#document.setEnabled(isEnabled);
	}

	refresh(): void {
		if (this.#isStopped) return;
		this.#document.refresh();
		this.#view.update(this.#document.status);
	}

	stop(): void {
		this.#isStopped = true;
		this.#document.stop();
		this.#attention.stop();
		this.#view.remove();
	}
}
