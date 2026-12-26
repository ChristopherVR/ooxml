import type { RecoveryOffer } from '../files/recover-dialog';
export type { RecoveryOffer } from '../files/recover-dialog';
import { createRecoveryScheduler } from '../recovery-scheduler';
import { indexedDbRecoveryStore as openRecoveryStore } from '../files/indexed-db-recovery';
import {
	RecoverySlot,
	replaceRecovery,
	type RecoveryEntry,
	type RecoveryStore,
} from '../files/recovery-store';
import { writeBetweenMacros, type MacroRuns } from '../vba/session/turns';
import type { ViewerController } from './controller';

export { storageRecoveryStore, type RecoveryStore } from '../files/recovery-store';

export function indexedDbRecoveryStore(factory?: IDBFactory): RecoveryStore | undefined {
	return openRecoveryStore('ooxml-visio-recovery', 'drawings', factory);
}

/** A store in memory, for tests and for hosts without browser storage. */
export function memoryRecoveryStore(): RecoveryStore & { entries: Map<string, RecoveryEntry> } {
	const entries = new Map<string, RecoveryEntry>();
	return {
		entries,
		get: async (name) => entries.get(name),
		put: async (entry) => void entries.set(entry.name, { ...entry, bytes: entry.bytes.slice() }),
		delete: async (name) => void entries.delete(name),
	};
}

interface Timers {
	setInterval(handler: () => void, ms: number): unknown;
	clearInterval(id: unknown): void;
}

const sameBytes = (a: Uint8Array, b: Uint8Array): boolean =>
	a.byteLength === b.byteLength && a.every((value, index) => value === b[index]);

/**
 * File > Options > Save > AutoRecover. While it is on, a drawing with unsaved changes is copied to
 * the store every few minutes and when the page is hidden. Opening a file whose name has a kept
 * copy offers it back, and saving a copy (File > Save) removes it, since the copy then exists as a
 * file. A kept copy is offered even after the option is switched off: the data is already there.
 */
export class ViewerAutoRecover {
	#enabled = false;
	readonly #scheduler: ReturnType<typeof createRecoveryScheduler>;
	#lookup = 0;
	#slot = new RecoverySlot();
	#source = -1;
	constructor(
		private readonly controller: ViewerController,
		private readonly fileName: () => string,
		/** The store, or a getter read at each use so a host can swap it (the `storage` property). */
		store: RecoveryStore | undefined | (() => RecoveryStore | undefined),
		private readonly offer: (offer: RecoveryOffer) => void,
		private readonly now: () => number = () => Date.now(),
		timers: Timers = globalThis as unknown as Timers,
		private readonly restore: (bytes: Uint8Array, requiresCopy: boolean) => Promise<void> = (
			bytes,
		) => controller.load(bytes),
		private readonly project?: {
			dirty(): boolean;
			requiresCopy?(): boolean;
			snapshot(bytes: Uint8Array): Promise<Uint8Array>;
			readonly macros?: MacroRuns;
		},
	) {
		this.#store = typeof store === 'function' ? store : () => store;
		this.#scheduler = createRecoveryScheduler({
			timers: {
				set: (handler, ms) => timers.setInterval(handler, ms),
				clear: (id) => timers.clearInterval(id),
			},
			repeating: true,
			tick: () => {
				void this.saveNow();
			},
		});
	}
	readonly #store: () => RecoveryStore | undefined;
	private get store(): RecoveryStore | undefined {
		return this.#store();
	}
	/** Apply the option: copy every `minutes` minutes while `enabled`. */
	configure(enabled: boolean, minutes: number): void {
		this.#scheduler.clear();
		this.#enabled = enabled;
		if (this.#enabled) this.#scheduler.arm(minutes * 60_000);
	}
	get enabled(): boolean {
		return this.#enabled && !!this.store;
	}
	#name(): string {
		return this.fileName() || 'Drawing1.vsdx';
	}
	/** Copy the drawing now if it has unsaved changes; true when a copy was kept. */
	async saveNow(): Promise<boolean> {
		return (await this.#scheduler.run(() => this.#save())) ?? false;
	}
	async #save(): Promise<boolean> {
		const state = this.controller.state;
		const store = this.store;
		if (
			!this.#enabled ||
			!store ||
			(!state.edit.dirty && !this.project?.dirty()) ||
			!state.edit.sourceAvailable ||
			state.canEdit === false ||
			state.loading ||
			state.edit.busy
		)
			return false;
		try {
			const name = this.#name();
			const source = this.controller.sourceGeneration;
			if (source !== this.#source) {
				this.#slot = new RecoverySlot();
				this.#source = source;
			}
			const slot = this.#slot;
			const bytes = await writeBetweenMacros(
				this.project?.macros,
				() => {
					const drawing = this.controller.exportVsdx().bytes;
					return this.project?.snapshot(drawing) ?? drawing;
				},
				() => {
					if (source !== this.controller.sourceGeneration)
						throw new Error('Another drawing opened.');
				},
			);
			if (!this.#enabled || source !== this.controller.sourceGeneration || name !== this.#name())
				return false;
			return await slot.replace(store, name, {
				name,
				savedAt: this.now(),
				bytes,
				...(this.project?.requiresCopy?.() ? { requiresCopy: true } : {}),
			});
		} catch {
			return false;
		}
	}
	/** A copy of the drawing was saved as a file: the kept one is no longer needed. */
	saved(): void {
		// An older recovery write must finish before its copy is removed by an explicit save.
		const store = this.store;
		const name = this.#name();
		const slot = this.#slot;
		++this.#lookup;
		void this.#scheduler.run(async () => {
			if (store) await slot.replace(store, name).catch(() => {});
		});
	}
	/**
	 * A file has finished opening and has its name: look for a kept copy of it. Called by the viewer
	 * once the name is known (the controller reports the document before that).
	 */
	opened(): void {
		this.#slot = new RecoverySlot();
		this.#source = this.controller.sourceGeneration;
		const state = this.controller.state;
		if (
			!state.document ||
			state.loading ||
			!state.edit.sourceAvailable ||
			state.edit.dirty ||
			this.project?.dirty()
		)
			return;
		void this.#look();
	}
	async #look(): Promise<void> {
		const store = this.store;
		if (!store) return;
		const name = this.#name();
		const lookup = ++this.#lookup;
		const source = this.controller.sourceGeneration;
		const revision = this.controller.documentGeneration;
		const current = () => {
			const state = this.controller.state;
			return (
				lookup === this.#lookup &&
				source === this.controller.sourceGeneration &&
				revision === this.controller.documentGeneration &&
				name === this.#name() &&
				!state.loading &&
				!state.edit.busy &&
				!state.edit.dirty &&
				!this.project?.dirty() &&
				state.canEdit !== false &&
				state.edit.sourceAvailable
			);
		};
		let entry: RecoveryEntry | undefined;
		try {
			entry = await this.#scheduler.run(() => store.get(name));
		} catch {
			return;
		}
		if (!entry || !current()) return;
		// A copy identical to what just opened has nothing to give back (it is also what a restore
		// opens), so it is neither offered nor removed: it stays until a copy is saved.
		if (sameBytes(entry.bytes, this.controller.exportVsdx().bytes)) {
			this.#slot.accept(entry);
			return;
		}
		const kept = entry;
		this.offer({
			name: kept.name,
			savedAt: kept.savedAt,
			restore: async () => {
				if (!current())
					throw new Error('The drawing changed. Reopen the file to recover its copy.');
				await this.restore(kept.bytes, kept.requiresCopy === true);
				if (
					lookup === this.#lookup &&
					name === this.#name() &&
					sameBytes(kept.bytes, this.controller.exportVsdx().bytes)
				) {
					this.#source = this.controller.sourceGeneration;
					this.#slot.accept(kept);
				}
			},
			discard: async () => {
				const discarded = await this.#scheduler.run(() =>
					current() ? replaceRecovery(store, name, kept) : Promise.resolve(false),
				);
				if (!discarded)
					throw new Error('The drawing changed. Reopen the file to recover its copy.');
			},
		});
	}
	/** Also copy when the page is hidden, the last moment a closing tab reliably gets. */
	wire(doc: Document): () => void {
		const hidden = () => {
			if (doc.visibilityState === 'hidden') void this.saveNow();
		};
		doc.addEventListener('visibilitychange', hidden);
		return () => doc.removeEventListener('visibilitychange', hidden);
	}
	dispose(): void {
		++this.#lookup;
		this.#scheduler.dispose();
		this.#enabled = false;
	}
}
