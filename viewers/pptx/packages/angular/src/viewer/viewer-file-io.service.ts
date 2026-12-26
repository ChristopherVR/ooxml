/**
 * viewer-file-io.service.ts: Viewer-scoped state + logic for getting `.pptx`
 * bytes in and out of the viewer: the built-in File ▸ Open override signal (a
 * native-picker-loaded deck swapped in place ahead of the host `content`
 * input), serialising the current deck to bytes, triggering a browser
 * download, and resolving the loaded source bytes for collaboration's
 * elected-writer write-back.
 *
 * Extracted from {@link PowerPointViewerComponent}: the component keeps the
 * public {@link PowerPointViewerComponent.getContent} imperative-handle method
 * (documented host API, so it cannot move off the component) as a thin
 * delegate to {@link getContent} here. The component binds the few accessors
 * it alone owns (canEdit / host `content` input / onOpenFile override / editor
 * slides + template elements / the `contentChange` emitter) via {@link bind}.
 *
 * Provide it once on the viewer component (`providers: [ViewerFileIOService]`).
 */

import { inject, Injectable, signal } from '@angular/core';
import type {
	CompatibilityWarningToast,
	PptxSaveAcknowledgement,
	PptxSaveSnapshot,
	CloudDocumentController,
	CloudDocumentHostValues,
	CloudDocumentView,
	CloudFileProvider,
	CloudOpenedFile,
	DeckReplacementOptions,
	CreatedDocument,
	DeckSaveIntent,
	DocumentSaveReason,
	DocumentStorage,
	YDocLike,
} from 'ooxml-ui/pptx';
import {
	createCloudDocumentController,
	trackCollaborationSave,
	createSaveRevisionController,
	resolveCloudDocumentView,
	deliverPresentationResult,
	isSaveCancelled,
	isCleanAfterSave,
	savedPresentationRevision,
	exportDeckJson,
	createDeckReplacement,
	savedPresentationFileName,
	presentationSavedFormat,
} from 'ooxml-ui/pptx';
import type { PptxSaveFormat, PptxSection, PptxSlide } from 'pptx-viewer-core';

import { ExportService } from './export.service';
import { LiveDocumentService } from './live-document.service';
import { LoadContentService } from './load-content.service';
import { buildSaveSlides } from './template-mode';
import type { TemplateElementsBySlideId } from './template-mode';

/** Live host accessors the file-IO controller needs. */
/** The name and path the host gave the document it loaded. */
export type HostDocumentName = Pick<CloudDocumentHostValues, 'fileName' | 'filePath'>;

interface FileIOHost {
	readonly canEdit: () => boolean;
	readonly content: () => Uint8Array | ArrayBuffer | null;
	readonly onOpenFile: () => (() => void) | undefined;
	readonly slides: () => readonly PptxSlide[];
	readonly getCollaborationDoc?: () => YDocLike | undefined;
	readonly sections: () => readonly PptxSection[];
	readonly templateElementsBySlideId: () => TemplateElementsBySlideId;
	readonly emitContentChange: (bytes: Uint8Array) => void;
	/**
	 * File > Info > Protect Presentation state. When it carries a password every
	 * save below serialises through `saveEncrypted`, so the downloaded file is an
	 * encrypted OLE2 container instead of a plain ZIP.
	 */
	readonly saveIntent: () => DeckSaveIntent;
	/**
	 * Options > Accessibility > "feedback with sound", and Options > Save >
	 * "keep the last AutoRecover version": run once a Save/Save-As download
	 * actually completes.
	 */
	readonly afterSuccessfulSave: (format: PptxSaveFormat) => void;
	/**
	 * The open document's storage (the host `storage` input, or a cloud file's own): when set,
	 * Save / Save As go to `storage.save()`, not a download.
	 */
	readonly storage?: () => DocumentStorage | undefined;
	/**
	 * The host `storage` input itself, for chrome that lists recovery copies (Recent, Account);
	 * defaults to {@link storage}.
	 */
	readonly hostStorage?: () => DocumentStorage | undefined;
	/** Host `fileProviders` input: the File > Open cloud places. */
	readonly fileProviders?: () => readonly CloudFileProvider[] | undefined;
	/** The open document's name (host `fileName`, or a cloud file's): the saved copy's stem. */
	readonly fileName?: () => string | undefined;
	/** A Save / Save As failed (serialising, or the host's storage rejected). */
	readonly onSaveError?: (error: unknown) => void;
	/** Shows what a delivered save lost. */
	readonly onSaveNotice?: (toast: CompatibilityWarningToast) => void;
	/**
	 * The values a save is built from (the ones autosave watches), read when a save starts and
	 * when it lands: an edit in between keeps the document unsaved.
	 */
	readonly changeSources?: () => readonly unknown[];
	/** A Save / Save As landed with no edit while it was in flight: the document is clean. */
	readonly markSaved?: () => void;
	/** The host acknowledged the current save revision: drop the crash-recovery copy. */
	readonly discardRecovery?: () => void;
	/** Whether the open presentation has edits that no save has taken. */
	readonly isDirty?: () => boolean;
	/** The saves of the open document's storage. */
	readonly saves?: DeckReplacementOptions['saves'];
	/** The translator and the element a question mounts at. */
	readonly dialog?: DeckReplacementOptions['dialog'];
	/** File > New or Open could not read or create the presentation. */
	readonly onOpenError?: (message: string) => void;
	/** The slide on screen, and how to show one. */
	readonly activeSlide?: () => number;
	readonly goToSlide?: (index: number) => void;
	/** Whether a collaboration room owns the slides. */
	readonly isShared?: () => boolean;
}

@Injectable()
export class ViewerFileIOService {
	private readonly loader = inject(LoadContentService);
	private readonly exportSvc = inject(ExportService);

	/**
	 * Built-in File ▸ Open override of the host `content` input. The native
	 * picker sets this to swap the deck in place; a fresh `content` input clears
	 * it so external reloads always win.
	 */
	readonly contentOverride = signal<Uint8Array | ArrayBuffer | null>(null);

	private host: FileIOHost | null = null;
	private readonly live = inject(LiveDocumentService, { optional: true });

	/** File > New, Open, Recent and the cloud places: whether to ask, and what still applies. */
	readonly replacement = createDeckReplacement({
		...(this.live ? { live: this.live.controller } : {}),
		isDirty: () => this.host?.isDirty?.() ?? false,
		saves: {
			unsettled: () => this.host?.saves?.unsettled() ?? false,
			documentChanged: () => this.host?.saves?.documentChanged(),
		},
		dialog: () => this.host?.dialog?.() ?? { t: (key) => key },
		onError: (message) => this.host?.onOpenError?.(message),
		stored: {
			load: (bytes) => this.contentOverride.set(bytes),
			slide: () => this.host?.activeSlide?.() ?? 0,
			goTo: (index) => this.host?.goToSlide?.(index),
			isShared: () => this.host?.isShared?.() ?? false,
			documents: {
				identity: () => this.cloudDocument.identity(),
				savedAs: (fileName) => this.cloudDocument.savedAs(fileName),
				track: (serialize) => this.cloudDocument.track(serialize),
			},
		},
	});

	/** The last presentation File > New opened like a file: nothing for Protected View to protect. */
	private createdContent: Uint8Array | null = null;

	/** Whether the active content is a presentation the user just created. */
	isCreatedContent(): boolean {
		return this.createdContent !== null && this.contentOverride() === this.createdContent;
	}

	/** Open the bytes of a new presentation like a file. */
	openCreated(bytes: Uint8Array, host: HostDocumentName): void {
		this.startNewDocument(host);
		this.createdContent = bytes;
		this.contentOverride.set(bytes);
	}

	/** File > Open > Recent. */
	openRecentFile(key: string): void {
		void this.replacement.openRecent(key, this.storage(), (bytes) => {
			this.clearCloudFile();
			this.contentOverride.set(bytes);
		});
	}

	/**
	 * The file opened from a File > Open cloud place (shared `render/cloud-open`), mirrored into a
	 * signal: its storage, name and edit right apply until another document is loaded.
	 */
	private readonly cloudDocument = createCloudDocumentController();
	readonly cloudFile = signal<CloudOpenedFile | null>(null);
	/** Keeps the file of the open document while its own bytes are written. */
	readonly documents: Pick<CloudDocumentController, 'isPicked' | 'savedAs' | 'track'> =
		this.cloudDocument;
	/** Set while the open document was started with File > New and has no file of its own. */
	readonly createdDocument = signal<CreatedDocument | undefined>(undefined);

	constructor() {
		this.loader.trackOutput = trackCollaborationSave(this.cloudDocument.track, () =>
			this.host?.getCollaborationDoc?.(),
		);
		this.loader.getRoomSaveTemplates = () => this.host?.templateElementsBySlideId();
		this.cloudDocument.subscribe(() => {
			const { file, created } = this.cloudDocument.getSnapshot();
			this.cloudFile.set(file);
			this.createdDocument.set(created);
		});
	}

	/** Wire the host accessors (called once from the component constructor). */
	bind(host: FileIOHost): void {
		this.host = host;
	}

	private requireHost(): FileIOHost {
		if (!this.host) {
			throw new Error('ViewerFileIOService.bind() was not called');
		}
		return this.host;
	}

	/** The currently active content: a picked-file override, else the host `content` input. */
	activeContent(): Uint8Array | ArrayBuffer | null {
		return this.contentOverride() ?? this.requireHost().content();
	}

	/** The loaded source `.pptx` bytes (for elected-writer write-back), if any. */
	sourceBytes(): Uint8Array | null {
		const content = this.activeContent();
		if (!content) {
			return null;
		}
		return content instanceof Uint8Array ? content : new Uint8Array(content);
	}

	/**
	 * Serialise the current presentation to `.pptx` bytes. When editing, this
	 * serialises the editor's edited deck so changes persist.
	 */
	async getContent(): Promise<Uint8Array> {
		const data = await this.serialize();
		// Mirror React's imperative handle: serialising the deck also notifies the
		// host so listeners wired to (contentChange) receive the latest bytes.
		this.requireHost().emitContentChange(data);
		return data;
	}

	/** Revision tracker behind {@link getSaveRevision}, {@link getSaveSnapshot} and {@link acknowledgeSave}. */
	private readonly saveRevision = createSaveRevisionController({
		getSources: () => this.host?.changeSources?.() ?? [],
		serialize: () => this.serialize(),
		ready: () => this.loader.whenDeckLoaded?.(),
		markClean: () => this.host?.markSaved?.(),
		discardRecovery: () => this.host?.discardRecovery?.(),
		// The host's own save (`storage` or a snapshot) must keep the file it opened.
		cloudDocument: this.cloudDocument,
	});

	/** The revision of the document as it is now; changes after every edit. */
	getSaveRevision(): number {
		return this.saveRevision.getRevision();
	}

	/** Serialise for a host that persists the deck itself: no `contentChange`, still dirty. */
	getSaveSnapshot(): Promise<PptxSaveSnapshot> {
		return this.saveRevision.snapshot();
	}

	/** The host persisted `revision`: the document is clean only if it is still current. */
	acknowledgeSave(revision: number): PptxSaveAcknowledgement {
		return this.saveRevision.acknowledge(revision);
	}

	/** Never part of a deck: wait for the rest of one that opened early. */
	private async wholeDeck(): Promise<void> {
		const waiting = this.loader.whenDeckLoaded?.();
		if (waiting) {
			await waiting;
		}
	}

	/** Serialize the deck without notifying the host. */
	private async serialize(): Promise<Uint8Array> {
		const host = this.requireHost();
		await this.wholeDeck();
		const intent = host.saveIntent();
		const data = host.canEdit()
			? await this.loader.saveSlides(
					() => buildSaveSlides(host.slides(), host.templateElementsBySlideId()),
					undefined,
					host.sections(),
					intent,
				)
			: await this.loader.getContent(intent);
		return data;
	}

	/**
	 * Serialise the current deck and trigger a browser download of the `.pptx`.
	 * Surfaced on the mobile toolbar so saving is reachable without the desktop
	 * ribbon's File tab.
	 */
	/** The host `storage` input, for chrome that lists recovery copies (Recent, Account). */
	storage(): DocumentStorage | undefined {
		return this.host?.hostStorage ? this.host.hostStorage() : this.host?.storage?.();
	}

	/** The host's File > Open cloud places (empty when it passed none). */
	fileProviders(): readonly CloudFileProvider[] {
		return this.host?.fileProviders?.() ?? [];
	}

	/**
	 * What the viewer uses for storage, edit right, name and recovery key: the host's own, or the
	 * open cloud file's (shared {@link resolveCloudDocumentView}).
	 */
	documentView(host: CloudDocumentHostValues): CloudDocumentView {
		return resolveCloudDocumentView(this.cloudFile(), host, this.createdDocument());
	}

	/**
	 * File > Open > a cloud place: load the bytes like any open (a user load, history reset), then
	 * let the file's storage, name and edit right apply.
	 */
	openCloudFile(file: CloudOpenedFile): void {
		void this.replacement.open({
			read: () => file,
			load: () => {
				this.contentOverride.set(file.bytes);
				this.cloudDocument.open(file);
			},
		});
	}

	/**
	 * File > New: the cloud file, and the host's file name and path, belong to the replaced
	 * document, so no later save or autosave reaches them.
	 */
	startNewDocument(host: HostDocumentName): void {
		this.cloudDocument.startNew(host);
	}

	/** The host's `content` changed: another document, unless it hands back what it was given. */
	hostContent(content: Uint8Array | ArrayBuffer | null | undefined): void {
		this.contentOverride.set(null);
		this.cloudDocument.hostContent(content);
	}

	/** Another document was loaded (device or recent). */
	clearCloudFile(): void {
		this.cloudDocument.clear();
	}

	/** File > Save, reported to host storage as `save`. */
	async save(): Promise<void> {
		await this.saveAs('pptx', 'save');
	}

	/**
	 * Write `format` (`reason` is the command that ran: Save As unless given). A failure is
	 * reported through `onSaveError` and never rejects, so template handlers cannot leak it.
	 */
	async saveAs(format: PptxSaveFormat, reason: DocumentSaveReason = 'saveAs'): Promise<void> {
		try {
			await this.writeSave(format, reason);
		} catch (error) {
			if (isSaveCancelled(error)) return;
			console.error(`[PowerPointViewer] Save as .${format} failed:`, error);
			this.requireHost().onSaveError?.(error);
		}
	}

	private async writeSave(format: PptxSaveFormat, reason: DocumentSaveReason): Promise<void> {
		const host = this.requireHost();
		// Slides that arrive while the save waits are no later edit.
		await this.wholeDeck();
		const deck = this.replacement.saveStarted();
		const revision = savedPresentationRevision(host.changeSources?.() ?? []);
		const sourceName = host.fileName?.();
		const storage = host.storage?.();
		const intent = host.saveIntent();
		const slides = () => buildSaveSlides(host.slides(), host.templateElementsBySlideId());
		const targetFormat = reason === 'save' ? undefined : format;
		const bytes = host.canEdit()
			? await this.loader.saveSlides(slides, targetFormat, host.sections(), intent)
			: await this.loader.saveSlides(() => this.loader.slides(), targetFormat, undefined, intent);
		const savedFormat = presentationSavedFormat(bytes, format);
		const fileName = savedPresentationFileName(sourceName, savedFormat);
		const isEdited = () =>
			!!host.changeSources && !isCleanAfterSave(revision, host.changeSources());
		await deliverPresentationResult({
			storage,
			bytes,
			format: savedFormat,
			fileName,
			sourceName,
			reason,
			notify: host.onSaveNotice,
			download: (name, kind) => this.exportSvc.savePresentation(bytes, name, kind),
			open: {
				deck,
				isEdited,
				saved: (stored) => {
					host.emitContentChange(stored);
					// The host may have edited in its handler.
					if (isEdited()) return;
					if (host.changeSources) host.markSaved?.();
					host.afterSuccessfulSave(savedFormat);
				},
			},
		});
	}

	async saveAsPptx(): Promise<void> {
		await this.saveAs('pptx');
	}

	async saveAsPpsx(): Promise<void> {
		await this.saveAs('ppsx');
	}

	async saveAsPptm(): Promise<void> {
		await this.saveAs('pptm');
	}

	/** Legacy binary PowerPoint 97-2003 `.ppt`; `saveAs` picks the OLE2 MIME type. */
	async saveAsPpt(): Promise<void> {
		await this.saveAs('ppt');
	}

	/**
	 * File > Export > Export as JSON: serialise the live deck (templates merged
	 * back in when editing) to `pptx-viewer-json` and trigger the download.
	 * `sourceName` (the host `fileName` input) seeds the download filename. Throws while a deck
	 * that opened early is still loading, and after that load has failed.
	 */
	exportJson(sourceName?: string | null): void {
		const host = this.requireHost();
		if (this.loader.deckLoading()) {
			throw new Error('The presentation has not finished loading.');
		}
		const data = this.loader.parsedData();
		if (!data) {
			return;
		}
		const slides = host.canEdit()
			? buildSaveSlides(host.slides(), host.templateElementsBySlideId())
			: this.loader.slides();
		// `parsedData()` is the deck AS LOADED, so spreading it alone re-exports
		// the file's original show settings and silently drops every edit the
		// Slide Show tab and the Set Up dialog have made since. The save path
		// already reads the live signal; the JSON export has to as well, or
		// "export the live deck" is only true of the slides.
		exportDeckJson(
			{
				...data,
				slides: [...slides],
				presentationProperties: this.loader.presentationProperties(),
			},
			sourceName,
		);
	}

	/**
	 * File ▸ Open: host override (`onOpenFile` input) takes precedence; otherwise
	 * a built-in native picker loads the chosen presentation in place.
	 */
	openFile(): void {
		const host = this.requireHost();
		const override = host.onOpenFile();
		if (override) {
			override();
			return;
		}
		void this.replacement.openDevice((buffer) => {
			this.clearCloudFile();
			this.contentOverride.set(new Uint8Array(buffer));
		});
	}
}
