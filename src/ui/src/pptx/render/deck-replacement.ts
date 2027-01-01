import type { DocumentStorage, DocumentStoredVersion } from 'ooxml-core/embedding';

import { assertReplaceable } from '../../files/content-replacement';
import { clearSaveNotice } from '../../files/save-conflicts';
import { forgetFailedRecovery } from './autosave-recovery';
import { backstagePresentationBytes, readBackstageRecentFile } from './backstage';
import type { CloudDocumentController } from './cloud-open';
import type { LiveDocumentController } from './controller/live-document-controller';
import type { SaveProgressController } from './controller/save-progress-controller';
import { isThenable } from './is-thenable';
import { openPptxFile } from './open-file-picker';
import { rememberSessionDeck } from './session-restore';
import { confirmDiscardChangesDialog, type ViewerDialogContext } from './viewer-dialogs';

/**
 * File > New, Open, Recent, the cloud places and Version History put another presentation in this
 * one's place. This is the one decision behind them for every binding: ask first when work could be
 * lost, never let a slow New land on a presentation that was opened after it, and report what
 * failed.
 *
 * A host that sets new bytes or calls the viewer's API does not come through here, so it is never
 * asked. Neither is one that handles File > Open itself (`onOpenFile`): what becomes of the open
 * presentation is its decision, and so is the question (the suite opens another tab).
 */
export interface DeckReplacementOptions {
	/** Whether the open presentation has edits that no save has taken. */
	isDirty: () => boolean;
	/** The saves of the open presentation: one that runs or failed may still lose work. */
	saves: Pick<SaveProgressController, 'unsettled' | 'documentChanged'>;
	/** The translator and the element the question mounts at, read when it is asked. */
	dialog: () => ViewerDialogContext;
	/** Reading or creating the other presentation failed. */
	onError: (message: string, error: unknown) => void;
	/** How the open presentation takes the version its storage holds; none in a view that never saves. */
	stored?: StoredDeckHost;
	/** With live changes, what a save combined is shown as changes of the open presentation. */
	live?: Pick<LiveDocumentController, 'attach' | 'loaded' | 'loading' | 'saved' | 'show'>;
}

export interface StoredDeckHost {
	/** Loads the bytes and nothing else: the presentation keeps its file, name and storage. */
	load: (bytes: Uint8Array) => unknown;
	/** The slide on screen, and how to show one (clamped); the new version opens at the same one. */
	slide: () => number;
	goTo: (index: number) => void;
	/** Whether a room owns the slides, so that no other version may take their place. */
	isShared: () => boolean;
	documents: Pick<CloudDocumentController, 'identity' | 'savedAs' | 'track'>;
}

export interface OpenReplacement<T> {
	/** Gives the presentation: the picker, the recent file. Nothing to open is null. */
	read: () => T | null | undefined | Promise<T | null | undefined>;
	/** Loads what was read. */
	load: (file: T) => unknown;
	/** What this browser tab reopens after a refresh, once the presentation is on screen. */
	remember?: (file: T) => { fileName: string; data: Uint8Array };
}

export interface NewReplacement {
	templateId: string;
	/**
	 * Whether New opens like a file instead of swapping the slides: the open deck has no whole
	 * package yet, Undo could not give it its file back, or Protected View locks it.
	 */
	opensAsFile: () => boolean;
	/** Whether Undo brings the old slides back after {@link swap}; then nothing is lost. */
	undoable: boolean;
	/** Swaps the slides of the open deck. */
	swap: () => void;
	/** Loads the new presentation like a file. */
	load: (bytes: Uint8Array) => unknown;
}

export interface DeckReplacement {
	/** Asks before `read`, so no picker opens after a "no". Tells whether something was loaded. */
	open: <T>(request: OpenReplacement<T>) => Promise<boolean>;
	/** File > Open > this device. */
	openDevice: (load: (buffer: ArrayBuffer) => unknown) => Promise<boolean>;
	/** File > Open > Recent. */
	openRecent: (
		key: string,
		storage: DocumentStorage | undefined,
		load: (bytes: Uint8Array) => unknown,
	) => Promise<boolean>;
	/** Version History: a version that is not loaded after all stays on offer. */
	restoreVersion: (bytes: Uint8Array, load: (bytes: Uint8Array) => unknown) => Promise<void>;
	/**
	 * Shows the version its storage holds in place of the open presentation. `adopt` tells that it
	 * includes every edit made here, and runs when it takes over. Rejects, with the presentation as it was, when it may not be replaced. Resolves once
	 * the version is on screen, so never when its load fails or another one takes over.
	 */
	showStored: (version: DocumentStoredVersion, adopt?: () => void) => Promise<void>;
	/** A save of the open presentation went to `fileName` in `storage`. */
	savedAs: (fileName: string, storage: DocumentStorage) => void;
	/** Call when a save of the open presentation starts, and pass on what it gives. */
	saveStarted: () => SavingDeck;
	dialog: () => ViewerDialogContext;
	/** The element under which to tell what a save did. */
	noticeAfter: () => Element | null;
	/** File > New. */
	create: (request: NewReplacement) => Promise<void>;
	/** Every load calls this as it starts, whoever asked for it. */
	loadStarted: () => void;
	/** File > Open has opened the editor while slides still parse. Only remember its source. */
	editable: (local?: boolean) => void;
	/** Every load calls this when the whole presentation is there, never after a failure. */
	loaded: () => void;
}

/** The presentation that a save writes. The save may outlast it. */
export interface SavingDeck extends Pick<
	DeckReplacement,
	'dialog' | 'noticeAfter' | 'savedAs' | 'showStored'
> {
	/** Whether it still is the open one, so that what became of the save is about that. */
	isOpen: () => boolean;
}

export function createDeckReplacement(options: DeckReplacementOptions): DeckReplacement {
	let loads = 0;
	let asking = false;
	/** The tab's deck after a refresh: of the load asked for here, then of the one that runs. */
	type Opening = { remember?: () => void; complete?: () => void };
	let requested: Opening | undefined;
	let loading: Opening | undefined;
	/** The load that starts next is one of {@link DeckReplacement.showStored}. */
	let isStored = false;
	const noticeAfter = (): Element | null => {
		const root = options.dialog().host;
		const find = (selector: string) => (root as Element | undefined)?.querySelector(selector);
		return (
			find('[data-pptx-chrome="body"]')?.previousElementSibling ??
			find('[data-pptx-chrome="ribbon"]') ??
			null
		);
	};

	/** Whether the request may go on. Without a question this answers in the same task. */
	const mayReplace = (kind: 'new' | 'open'): true | Promise<boolean> => {
		if (!options.isDirty() && !options.saves.unsettled()) {
			return true;
		}
		// A second command while the question is up is not a second question.
		if (asking) {
			return Promise.resolve(false);
		}
		asking = true;
		const before = loads;
		return confirmDiscardChangesDialog(kind, options.dialog())
			.then((agreed) => agreed && loads === before)
			.finally(() => {
				asking = false;
			});
	};

	const run = async (work: () => Promise<void>): Promise<void> => {
		try {
			await work();
		} catch (error) {
			options.onError(options.dialog().t('pptx.viewer.loadError'), error);
		}
	};

	const open = async <T>({ read, load, remember }: OpenReplacement<T>): Promise<boolean> => {
		let opened = false;
		await run(async () => {
			const answer = mayReplace('open');
			if (answer !== true && !(await answer)) {
				return;
			}
			const before = loads;
			const found = read();
			// A file at hand loads in the same task.
			const file = isThenable<T | null | undefined>(found) ? await found : found;
			if (file && loads === before) {
				loads += 1;
				opened = true;
				options.live?.loading();
				requested = remember && {
					remember: () => {
						const { fileName, data } = remember(file);
						void rememberSessionDeck(fileName, data);
					},
				};
				await load(file);
			}
		});
		return opened;
	};

	const replacement: DeckReplacement = {
		loadStarted() {
			loads += 1;
			options.live?.loading();
			loading = requested;
			requested = undefined;
			options.saves.documentChanged();
			// What the last save did is about the presentation that goes, not about its stored version.
			if (!isStored) clearSaveNotice(noticeAfter());
			isStored = false;
		},
		editable(local = true) {
			if (local) loading?.remember?.();
			if (loading) delete loading.remember;
		},
		loaded() {
			replacement.editable();
			loading?.complete?.();
			loading = undefined;
			options.live?.loaded();
		},
		open,
		openDevice: (load) =>
			open({
				read: openPptxFile,
				load: ({ buffer }) => load(buffer),
				remember: ({ file, buffer }) => ({ fileName: file.name, data: new Uint8Array(buffer) }),
			}),
		openRecent: (key, storage, load) =>
			open({
				read: () => readBackstageRecentFile(key, storage),
				load,
				// A host's Recent entry belongs to its storage, never to a browser session.
				...(storage ? {} : { remember: (data: Uint8Array) => ({ fileName: key, data }) }),
			}),
		async restoreVersion(bytes, load) {
			if (!(await open({ read: () => bytes, load }))) {
				forgetFailedRecovery(bytes);
			}
		},
		dialog: options.dialog,
		noticeAfter,
		savedAs(fileName, storage) {
			options.stored?.documents.savedAs(fileName);
			options.live?.saved(storage);
		},
		saveStarted() {
			const { dialog, savedAs, showStored } = replacement;
			const identity = () => options.stored?.documents.identity();
			const saving = identity();
			return { dialog, noticeAfter, savedAs, showStored, isOpen: () => identity() === saving };
		},
		async showStored(version, adopt) {
			const { bytes, fileName } = version;
			const { stored } = options;
			assertReplaceable({ open: !!stored, shared: stored?.isShared() });
			// Without `adopt` the user gave up their edits, and the undo steps of these with them.
			if (adopt && (await options.live?.show(version))) return adopt();
			const slide = stored!.slide();
			// The host may hand these bytes back as its content: they are this presentation.
			await stored!.documents.track(async () => bytes);
			adopt?.();
			stored!.documents.savedAs(fileName);
			loads += 1;
			isStored = true;
			// A binding may rebuild its whole view for a load, and only then has a place for a notice.
			const shown = new Promise<void>((resolve) => {
				requested = {
					complete: () => {
						stored!.goTo(slide);
						resolve();
					},
				};
			});
			await stored!.load(bytes);
			await shown;
		},
		create: ({ templateId, opensAsFile, undoable, swap, load }) =>
			run(async () => {
				if (opensAsFile() || !undoable) {
					const answer = mayReplace('new');
					if (answer !== true && !(await answer)) {
						return;
					}
				}
				// Read again: the deck may have become whole while the question was up.
				if (!opensAsFile()) {
					swap();
					return;
				}
				const before = loads;
				const wasDirty = options.isDirty();
				const bytes = await backstagePresentationBytes(templateId);
				// The first edits may have come while the bytes were built.
				if (loads === before && !wasDirty && options.isDirty() && !(await mayReplace('new'))) {
					return;
				}
				if (loads === before) {
					loads += 1;
					await load(bytes);
				}
			}),
	};
	options.live?.attach(replacement);
	return replacement;
}
