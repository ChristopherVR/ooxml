import type {
	DocumentSaveMeta,
	DocumentStorage,
	DocumentStoredVersion,
	StorageMerger,
} from 'ooxml-core/embedding';
import type { OfficeTitleBarAutosave } from '../controls';
import type { LiveStatus } from '../files/live-document';
import type { ViewerController, ViewerState } from './controller';
import type { CancellableParser } from './worker-parser';

/** Whether both hold the same file: a host may make a new storage object with the same `live`. */
export const isSameLive = (a: DocumentStorage, b: DocumentStorage | undefined): boolean =>
	a === b || (!!a.live && a.live === b?.live);

/** What live changes need of the viewer they run in. */
export interface LiveViewer {
	readonly controller: ViewerController;
	readonly root: ShadowRoot;
	/** Where File > Save puts the open drawing. */
	storage(): DocumentStorage | undefined;
	/** The drawing has a file in that storage, and nothing else, such as a room, keeps it up to date. */
	hasFile(): boolean;
	locale(): string;
	/** Changes with every edit, of the drawing or its macros, and every load. */
	revision(): unknown;
	isDirty(): boolean;
	/** Something is under way in which the drawing must not change. */
	isBusy(): boolean;
	/** File > Save would write the file without asking or making a copy. */
	canSave(): boolean;
	/** The drawing as File > Save writes it. */
	exportDrawing(): Promise<{ bytes: Uint8Array; keepOriginal?: boolean }>;
	saveMeta(bytes: Uint8Array, keepOriginal: boolean | undefined): Promise<DocumentSaveMeta>;
	/** What was exported at `revision` is stored under `fileName`. */
	stored(fileName: string, revision: unknown): void;
	/** A version by others is shown; with `project`, its macros are other ones. */
	shown(version: { bytes: Uint8Array; fileName: string }, project: boolean): void;
	announce(message: string): void;
	/** Shows a message under the ribbon in place of the last one, or none. */
	notice(message: string | undefined): void;
	/** A parser of its own: the reads of one cancel each other. */
	createParser(): CancellableParser;
	/** The state changed: raises `live-status` and draws the title bar. */
	changed(status: LiveStatus): void;
	/** The drawing has no live changes any more. */
	stopped(): void;
}

/** The part of the title bar that live changes fill in. */
export interface LiveTitle {
	autosave: OfficeTitleBarAutosave;
	/** In the place that otherwise says whether the drawing is saved. */
	status: string;
	isWorking: boolean;
}

/** Live changes of the open drawing, once their code is here. */
export interface LiveDrawing {
	readonly merge: StorageMerger;
	readonly status: LiveStatus;
	setEnabled(isEnabled: boolean): void;
	/** Something else than the drawing itself was edited: its macros. */
	edited(): void;
	/** The user saved it. */
	saved(): void;
	/** Shows the version that a save of the user stored, like any other version by others. */
	showStored(version: DocumentStoredVersion): Promise<void>;
	title(state: ViewerState): LiveTitle;
	stop(): void;
}

/**
 * Follows the open drawing while its storage offers the changes of others (`DocumentStorage.live`).
 * Everything else about it loads then, so other drawings only pay for the question.
 */
export class ViewerLive {
	#storage: DocumentStorage | undefined;
	#source: number | undefined;
	#isEnabled = true;
	#drawing: LiveDrawing | undefined;
	constructor(private readonly viewer: LiveViewer) {}

	/** Starts or stops for what is open now; called after everything that can change the answer. */
	sync(): void {
		const { controller } = this.viewer;
		if (controller.destroyed) return this.stop();
		const { document, edit, loading } = controller.state;
		if (loading) return;
		const storage = this.viewer.storage();
		const source = controller.sourceGeneration;
		if (source !== this.#source) {
			this.stop();
			this.#source = source;
			this.#isEnabled = true;
		}
		const isWanted =
			!!storage?.live &&
			document?.format === 'vsdx' &&
			edit.sourceAvailable &&
			this.viewer.hasFile();
		if (!isWanted) return this.stop();
		if (storage === this.#storage) return;
		this.stop();
		this.#storage = storage;
		void import('./viewer-live-drawing').then(
			({ followDrawing }) => {
				if (this.#storage !== storage || this.#drawing) return;
				this.#drawing = followDrawing(this.viewer, storage, this.#isEnabled);
				this.viewer.changed(this.#drawing.status);
			},
			// Without the code the drawing is saved as before.
			() => this.stop(),
		);
	}
	stop(): void {
		this.#storage = undefined;
		const drawing = this.#drawing;
		if (!drawing) return;
		this.#drawing = undefined;
		drawing.stop();
		this.viewer.stopped();
	}
	/** The storage has the drawing as another file now, which has to be followed instead. */
	restart(): void {
		this.stop();
		this.sync();
	}
	/** The storage whose file the open drawing is known to be. */
	get followed(): DocumentStorage | undefined {
		return this.#drawing && this.#storage;
	}
	/** Undefined while the open drawing has no live changes. */
	get drawing(): LiveDrawing | undefined {
		return this.#drawing;
	}
	get isEnabled(): boolean {
		return this.#isEnabled;
	}
	setEnabled(isEnabled: boolean): void {
		this.#isEnabled = isEnabled;
		this.#drawing?.setEnabled(isEnabled);
	}
}
