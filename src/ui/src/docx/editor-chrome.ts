import type { DocumentView } from './document-views';
import type { RibbonElement } from './ribbon-tab-api';
import type { DocumentModel } from 'ooxml-core/docx';
import {
	type CloudFileProvider,
	type CloudOpenedFile,
	documentSaveMeta,
	documentSaveReason,
	createLazyMerger,
	type DocumentSaveReason,
	type DocumentStorage,
} from 'ooxml-core/embedding';
import { createBackstage, type Backstage } from './backstage';
import type { BackstageHandlers } from './backstage-pages';
import type { BackstageOptions, BackstageOptionKey } from './backstage-options';
import {
	announceFileCommand,
	downloadBytes,
	downloadText,
	docxFileName,
	savedWordFileName,
	wordCopyName,
	wordOutputExtension,
	withExtension,
	type FileCommand,
} from './file-commands';
import { documentStats, mergeDocxSnapshots, plainText } from 'ooxml-core/docx';
import { localizeElement, translate, translateUiText, type EditorLocale } from './localization';
import { createRibbonActions, type RibbonActions } from './ribbon-actions';
import type { LiveChanges } from './live-changes';
import { createStatusBar, type StatusBar } from './status-bar';
import type { ResolvedWordCustomization, WordRegionContext } from './customization';
import { confirmDialog } from '../dialog/message-dialogs';
import {
	attachShareDialog,
	type ShareDialogController,
	type ShareDialogHost,
} from '../dialog/share-controller';
import { isSaveCancelled, saveResolvingConflicts } from '../files/save-conflicts';
import { questionBeforeChoosing } from '../files/replace-question';
import { saveProgressLabel } from '../controls-chrome';
import { createSignatureChrome, type SignatureChrome } from '../notices/signature-chrome';
import { createTitleBar, type SaveState, type TitleBar } from './title-bar';
import { giveFeedback } from '../chrome/accessibility-host';
import { createQuickAccessPreferences } from '../chrome/quick-access';
import type { EditorPdfOptions } from './pdf/editor-pdf';
import type { PdfOptionsDialog } from './pdf/pdf-options-dialog';
import type { PdfOptionsContext } from './pdf/pdf-options-form';

/** What the chrome needs from the editor element; keeps component.ts free of chrome details. */
export interface ChromeHost {
	element: HTMLElement;
	model(): DocumentModel;
	/** Changes when another file opens or a room is joined, not when the open one is edited. */
	fileGeneration?(): number;
	/** Changes only when another file opens. */
	openedFile?(): number;
	/** Changes with each edit. */
	revision?(): number;
	/** The serializer must remove an untrusted project. Leave the source and recovery data intact. */
	saveCopyOnly?(): boolean;
	wordExtension?(): 'docx' | 'docm' | 'dotx' | 'dotm';
	binaryCopyAvailable?(): boolean;
	ribbon(): HTMLElement | undefined;
	wordCount(): number;
	showWordCount(anchor: HTMLElement): void;
	/** Opens the Accessibility pane from the status bar. */
	showAccessibility?(): void;
	locale(): EditorLocale;
	readOnly(): boolean;
	setReadOnly(readOnly: boolean): void;
	newDocument(): void;
	/** `isPicked`: a file of this device, which the host's storage does not have. */
	load(
		bytes: Uint8Array,
		fileName: string,
		cloud?: OpenedCloudFile,
		isPicked?: boolean,
	): Promise<void>;
	/** Shows the stored version of the open file in place of its content (see `replaceContent`). */
	replaceContent?(bytes: Uint8Array): Promise<void>;
	/** Opens the open file again from the storage it came from. */
	reopen?(bytes: Uint8Array, fileName: string): Promise<void>;
	save(kind?: 'document' | 'template' | 'doc' | 'copy'): Promise<Uint8Array>;
	/** Until no macro of the document runs; undefined when none does. */
	macrosIdle?(): Promise<void> | undefined;
	/** The document as a PDF (File > Export > Create a PDF), with the Options step's choices. */
	exportPdf(options?: EditorPdfOptions): Promise<{ bytes: Uint8Array }>;
	/** What the PDF Options step can offer (current page, selection). */
	pdfContext?(): PdfOptionsContext;
	/** Host-owned storage for Save and Open, when the host set one. */
	storage?(): DocumentStorage | undefined;
	/** Live changes of the open file, and its edits as they count them. */
	live?(): LiveChanges | undefined;
	/** Cloud places File > Open offers next to this device. */
	fileProviders?(): readonly CloudFileProvider[];
	/** A save failed after its bytes were made: what was said of them has to be said again. */
	saveFailed?(): void;
	recovery?: BackstageHandlers['recovery'];
	print(): void;
	history(key: 'undo' | 'redo'): void;
	toggleComments(): void;
	/** Whether a collaboration session is live (Share then reads pressed). */
	collaborating(): boolean;
	/** The session the Share dialog starts, joins and stops (the element's `collaboration`). */
	share(): ShareDialogHost;
	/** The name the Share dialog suggests (the review author). */
	userName(): string;
	setViewMode(mode: DocumentView): void;
	setZoom(percent: number): void;
	reportError(error: Error): void;
	/** Mirrors the title bar's save state into `element.dirty`. */
	saveStateChanged?(state: SaveState): void;
	/** Editor options shown on File > Options. */
	options(): BackstageOptions;
	manageAddIns(): void;
	/** Opens the user's dictionary at the host's spelling service. */
	customDictionary(): void;
	setOption(key: BackstageOptionKey, value: string): void;
	hiddenActions(): readonly string[];
	setHiddenActions(ids: string[]): void;
	/** The resolved host customisation (`customization` property). */
	customization(): ResolvedWordCustomization;
	/** The context of a host region (a File tab page). */
	regionContext(region: string): WordRegionContext;
	/** File > Info > Check for Issues: opens the Document Inspector. */
	inspectDocument?(): void;
	personalInformation?: BackstageHandlers['personalInformation'];
}

/** What a file from a cloud place leaves behind in the editor. */
export type OpenedCloudFile = Pick<CloudOpenedFile, 'storage' | 'canEdit'>;

export const DEFAULT_FILE_NAME = 'Document1.docx';

/** Combines this document with a newer stored version of it; the engine loads on first use. */
export const mergeWordFiles = createLazyMerger(async () => mergeDocxSnapshots);

type DiscardQuestion =
	| 'Discard unsaved changes and open another document?'
	| 'Discard unsaved changes and start a new document?'
	| 'Discard unsaved changes and close this document?';

/**
 * Title bar, ribbon tab-row actions (editing mode, Comments, Share), File tab/backstage, status
 * bar and the default browser file workflow.
 */
export class EditorChrome {
	readonly titleBar: TitleBar;
	readonly ribbonActions: RibbonActions;
	readonly backstage: Backstage;
	readonly statusBar: StatusBar;
	/** The signature badge (status bar) and load notice (under the ribbon). */
	readonly signatures: SignatureChrome;
	readonly fileInput: HTMLInputElement;
	/** File > Export > Create a PDF's Options step, loaded and added on first use. */
	private pdfOptions: Promise<PdfOptionsDialog> | undefined;
	private ribbon: RibbonElement | undefined;
	private shareDialog: ShareDialogController | undefined;
	private _fileName = DEFAULT_FILE_NAME;
	/** The name the file has, with the extension it was opened with. */
	sourceName = DEFAULT_FILE_NAME;
	private state: SaveState = 'saved';

	constructor(private readonly host: ChromeHost) {
		const quickAccess = createQuickAccessPreferences(
			host.element.ownerDocument,
			'docx',
			(command) => command.kind === 'file' && host.customization().fileCommands.has(command.id),
		);
		this.titleBar = createTitleBar(
			{
				fileCommand: (command) => void this.run(command),
				history: (key) => host.history(key),
				autosave: (isEnabled) => host.live?.()?.setEnabled(isEnabled),
				ribbon: () => host.ribbon(),
			},
			quickAccess,
		);
		this.ribbonActions = createRibbonActions({
			setReadOnly: (readOnly) => host.setReadOnly(readOnly),
			toggleComments: () => host.toggleComments(),
			share: () => void this.run('share'),
		});
		this.backstage = createBackstage({
			fileCommand: (command, fileName) => void this.run(command, fileName),
			sharing: () => host.share(),
			close: () => this.closeBackstage(),
			summary: () => ({
				fileName: this._fileName,
				extension: host.wordExtension?.() ?? 'docx',
				binaryCopyAvailable: host.binaryCopyAvailable?.() === true,
				model: host.model(),
				words: host.wordCount(),
				stats: documentStats(host.model()),
				saveState: this.state,
			}),
			...(host.recovery ? { recovery: host.recovery } : {}),
			options: () => host.options(),
			manageAddIns: () => host.manageAddIns(),
			customDictionary: () => host.customDictionary(),
			macrosDisabled: () => host.element.hasAttribute('disable-macros'),
			setOption: (key, value) => host.setOption(key, value),
			quickAccess,
			refreshQuickAccess: () => this.titleBar.relocalize(),
			readOnly: () => host.readOnly(),
			setProperty: (key, value) => {
				// A read-only document keeps its properties, as Excel's Info page does.
				if (host.readOnly()) return;
				const model = host.model();
				if ((model.properties?.[key] ?? '') === value) return;
				const next = { ...model.properties };
				if (value) next[key] = value;
				else delete next[key];
				if (Object.keys(next).length) model.properties = next;
				else delete model.properties;
				host.live?.()?.edited();
				this.setSaveState('dirty');
			},
			ribbon: () => host.ribbon(),
			hiddenActions: () => host.hiddenActions(),
			setHiddenActions: (ids) => host.setHiddenActions(ids),
			customization: () => host.customization(),
			regionContext: (region) => host.regionContext(region),
			fileProviders: () => host.fileProviders?.() ?? [],
			openCloudFile: (file) => this.openCloudFile(file),
			locale: () => host.locale(),
			...(host.personalInformation ? { personalInformation: host.personalInformation } : {}),
			inspectDocument: () => {
				this.closeBackstage();
				host.inspectDocument?.();
			},
		});
		this.statusBar = createStatusBar({
			setViewMode: (mode) => host.setViewMode(mode),
			setZoom: (percent) => host.setZoom(percent),
			showCompatibilityNotes: () => this.backstage.open('info'),
			showWordCount: (anchor) => host.showWordCount(anchor),
			showAccessibility: () => host.showAccessibility?.(),
		});
		this.signatures = createSignatureChrome(document, () => this.backstage.open('info'));
		this.statusBar.element.append(this.signatures.badge);
		this.fileInput = document.createElement('input');
		this.fileInput.type = 'file';
		this.fileInput.accept = '.docx,.docm,.dotx,.dotm,.doc,.rtf,.odt,.ott,.fodt,.pdf';
		this.fileInput.hidden = true;
		this.fileInput.className = 'dve-file-input';
		this.fileInput.addEventListener('change', () => void this.openSelectedFile());
		this.titleBar.setFileName(this._fileName);
		this.titleBar.setSaveState(this.state);
		this.statusBar.setViewMode('draft');
		this.statusBar.setZoom(100);
	}

	/** Adds the chrome around an existing frame: title bar first, status bar and backstage last. */
	mount(frame: HTMLElement, ribbon: HTMLElement): void {
		frame.prepend(this.titleBar.element);
		frame.append(
			this.statusBar.element,
			this.backstage.element,
			this.backstage.optionsDialog,
			this.fileInput,
		);
		this.ribbon = ribbon as RibbonElement;
		// Editing mode, Comments and Share at the right end of the tab row, as in Word.
		ribbon.append(this.ribbonActions.element);
		ribbon.after(this.titleBar.quickAccessRow, this.signatures.notice);
		// The File button belongs to the shared ribbon; it asks for the File view with this event.
		ribbon.addEventListener('office-ribbon-file', () => this.backstage.open('home'));
		// Share opens the dialog every product uses, unless a host takes the `share` command.
		this.shareDialog = attachShareDialog({
			container: frame,
			host: this.host.share(),
			roomPrefix: 'doc',
			defaults: () => ({ userName: this.host.userName() }),
			locale: () => this.host.locale(),
		});
		this.host.element.addEventListener('collaboration-change', () => {
			this.shareDialog?.refresh();
			this.backstage.sharingChanged();
			this.ribbonActions.setSharing(this.host.collaborating());
		});
	}

	get fileName(): string {
		return this._fileName;
	}
	set fileName(value: string) {
		this.sourceName = value || DEFAULT_FILE_NAME;
		this._fileName = docxFileName(value) || DEFAULT_FILE_NAME;
		this.titleBar.setFileName(this._fileName);
	}
	get isDirty(): boolean {
		return this.state === 'dirty';
	}

	setSaveState(state: SaveState): void {
		if (this.state === 'saving' && (state === 'saved' || state === 'saved-local'))
			giveFeedback('done');
		this.state = state;
		this.host.saveStateChanged?.(state);
		this.titleBar.setSaveState(state);
	}

	setLocale(locale: EditorLocale): void {
		for (const element of [this.titleBar.element, this.backstage.element, this.statusBar.element]) {
			element.dataset.editorLocale = locale;
			localizeElement(element, locale);
		}
		this.statusBar.relocalize();
		this.signatures.update(this.host.model().signatures, locale);
		this.backstage.relocalize();
		this.titleBar.relocalize();
		this.ribbonActions.relocalize(locale);
		this.shareDialog?.relocalize();
		void this.pdfOptions?.then((dialog) => dialog.setLocale(locale));
		const fileTab = this.host.ribbon()?.querySelector('.dve-file-tab');
		if (fileTab) fileTab.textContent = translate(locale, 'File');
		this.fileInput.setAttribute('aria-label', translate(locale, 'Open'));
		this.titleBar.setSaveState(this.state);
	}

	refresh(pageText: string, wordText: string): void {
		const model = this.host.model();
		this.statusBar.setPageAndWords(pageText, wordText);
		this.statusBar.setNoteCount(model.warnings.length);
		this.signatures.update(model.signatures, this.host.locale());
		this.statusBar.setLanguage(this.host.element.lang || '');
		this.titleBar.setReadOnly(this.host.readOnly());
		this.ribbonActions.setReadOnly(this.host.readOnly());
		this.ribbonActions.setSharing(this.host.collaborating());
	}

	/** Re-applies the host customisation to the File tab, title bar and ribbon actions. */
	applyCustomization(): void {
		const resolved = this.host.customization();
		// Hiding File while its backstage is open closes it; focus goes back to the ribbon.
		if (resolved.fileHidden && this.backstage.isOpen) this.closeBackstage();
		this.backstage.refresh();
		this.statusBar.setNotesAvailable(!resolved.fileHidden);
		this.signatures.setActivatable(!resolved.fileHidden);
		this.titleBar.relocalize();
		this.ribbonActions.element.noShare = resolved.fileCommands.has('share');
	}

	closeBackstage(): void {
		this.backstage.close();
		this.ribbon?.focusFile?.();
	}

	/** Runs a file command unless a host cancels the `file-command` event to handle it itself. */
	async run(command: FileCommand, fileName?: string): Promise<void> {
		// A command a host capability removed never runs, whichever entry point reached it.
		if (this.host.customization().fileCommands.has(command)) return;
		// One save of a document at a time: Save or Save As meanwhile is ignored, not queued.
		if ((command === 'save' || command === 'saveAs') && this.saving) {
			// The editor's own save is no answer to the user's: that one follows it.
			const { quiet } = this.pendingSave!;
			const file = this.host.openedFile?.();
			await quiet;
			if (!quiet || this.saving || this.host.openedFile?.() !== file) return;
		}
		const binary = command === 'saveAs' && /\.doc$/i.test(fileName?.trim() ?? '');
		if (command === 'saveAs' && fileName?.trim() && !binary) {
			const current = this.host.wordExtension?.() ?? 'docx';
			const chosen = /\.(do[ct][xm])$/i.exec(fileName.trim())?.[1]?.toLowerCase() ?? current;
			fileName = withExtension(
				fileName.trim(),
				wordOutputExtension(chosen.startsWith('dot'), current.endsWith('m')),
			);
		}
		if (!announceFileCommand(this.host.element, command, fileName)) return;
		try {
			if (command === 'new')
				await this.startBlank('Discard unsaved changes and start a new document?');
			else if (command === 'close') await this.closeDocument();
			else if (command === 'open') await this.open();
			else if (command === 'print') this.host.print();
			else if (command === 'exportPdf') await this.exportPdf();
			// A host that cancels `file-command` shares its own way; otherwise the Share dialog.
			else if (command === 'share') this.shareDialog?.open();
			else if (command === 'exportText')
				downloadText(plainText(this.host.model()), withExtension(this._fileName, 'txt'));
			else if (command === 'saveAs') {
				const target = fileName?.trim();
				if (!target) return;
				if (binary) {
					if (!this.host.binaryCopyAvailable?.())
						throw new Error('The original Word 97-2003 format cannot carry these changes.');
					// This is a local export. Never replace the connected file or
					// acknowledge an edit to the converted WordprocessingML session.
					const generation = this.host.fileGeneration?.();
					const source = this.sourceName;
					const endSave = this.beginSave();
					try {
						const bytes = await this.host.save('doc');
						if (generation === this.host.fileGeneration?.() && this.host.binaryCopyAvailable())
							downloadBytes(bytes, wordCopyName(target, source));
					} finally {
						endSave();
					}
					return;
				}
				// Save As then saves, announced as its own `save` so a host that takes over Save sees it.
				// A host that removed Save (`save: false`) gets neither that event nor `storage.save`:
				// Save As then only downloads, as an export.
				if (this.host.customization().fileCommands.has('save'))
					await this.saveDocument('saveAs', false, target);
				else if (announceFileCommand(this.host.element, 'save', target))
					await this.saveDocument('saveAs', true, target);
			} else if (command === 'save') await this.saveDocument('save');
			// Export the session's package, including its media, template type and trusted VBA.
			else if (command === 'export') {
				const generation = this.host.fileGeneration?.();
				const source = this.sourceName;
				const copyOnly = this.host.saveCopyOnly?.();
				const bytes = await this.host.save('copy');
				const name = await savedWordFileName(source, bytes);
				if (generation === this.host.fileGeneration?.())
					downloadBytes(bytes, copyOnly ? wordCopyName(name, source) : name);
			}
		} catch (cause) {
			if (isSaveCancelled(cause)) return;
			this.host.reportError(cause instanceof Error ? cause : new Error(String(cause)));
		}
	}

	/** Asks for the PDF options, then downloads the PDF; Cancel exports nothing. */
	private async exportPdf(): Promise<void> {
		const context = this.host.pdfContext?.() ?? { hasSelection: false };
		const options = await (await this.pdfOptionsDialog()).choose(context);
		if (!options) return;
		downloadBytes((await this.host.exportPdf(options)).bytes, withExtension(this._fileName, 'pdf'));
	}

	private pdfOptionsDialog(): Promise<PdfOptionsDialog> {
		this.pdfOptions ??= import('./pdf/pdf-options-dialog').then(({ createPdfOptionsDialog }) => {
			const dialog = createPdfOptionsDialog();
			dialog.setLocale(this.host.locale());
			// Next to the other dialogs, which `mount` puts just before the file input.
			this.fileInput.before(dialog.element);
			return dialog;
		});
		return this.pdfOptions;
	}

	/** The file (`openedFile`) of the latest save that has not ended. */
	private pendingSave:
		| { readonly file: number | undefined; readonly quiet: Promise<void> | undefined }
		| undefined;

	/** True while the document shown is being saved; the save of one that was replaced is not it. */
	get saving(): boolean {
		return !!this.pendingSave && this.pendingSave.file === this.host.openedFile?.();
	}

	/** Marks the document shown as being saved, by itself or not, until the returned function runs. */
	beginSave(isQuiet = false): () => void {
		let ended = () => {};
		const quiet = isQuiet ? new Promise<void>((resolve) => (ended = resolve)) : undefined;
		const save = { file: this.host.openedFile?.(), quiet };
		this.pendingSave = save;
		return () => {
			if (this.pendingSave === save) this.pendingSave = undefined;
			ended();
		};
	}

	/**
	 * File > New started this document and the host's storage has not stored it yet. Its saves go out
	 * as Save As, so a host never writes it over the file that was open before. A new name or an
	 * assigned model does not end this (hosts echo the model back and rename the old file late).
	 */
	startedNew = false;

	/**
	 * Saves to the host's storage when there is one, else downloads a copy. An edit made while the
	 * save runs keeps the document dirty: the saved bytes do not contain it.
	 */
	private async saveDocument(
		reason: DocumentSaveReason,
		useStorage = true,
		target = this._fileName,
	): Promise<void> {
		const element = this.host.element;
		const file = this.host.openedFile?.();
		const current = () => this.host.openedFile?.() === file;
		const generation = this.host.fileGeneration?.();
		const storage = useStorage ? this.host.storage?.() : undefined;
		const { recovery } = this.host;
		const source = this.sourceName;
		const template = /\.dot[xm]$/i.test(target);
		const converting =
			reason === 'saveAs' && template !== (this.host.wordExtension?.() ?? 'docx').startsWith('dot');
		const copyOnly = converting || this.host.saveCopyOnly?.() === true;
		let previous = this.state;
		const acknowledge = recovery?.saveAcknowledgement();
		const endSave = this.beginSave();
		this.setSaveState('saving');
		let changes = false;
		const changed = () => (changes = true);
		element.addEventListener('document-change', changed);
		const running = this.host.macrosIdle?.();
		if (running) {
			await running;
			// What the macro still wrote is in the saved bytes, so it is no later edit.
			if (changes) previous = 'dirty';
			changes = false;
		}
		// A room joined meanwhile may show other content than the bytes saved.
		const live = this.host.live?.();
		let edits = live?.edits;
		const edited = () =>
			changes || live?.edits !== edits || this.host.fileGeneration?.() !== generation;
		try {
			const bytes = await (converting
				? this.host.save(template ? 'template' : 'document')
				: this.host.save());
			// Name the file by the saved package, including the final VBA state.
			let name = await savedWordFileName(target, bytes);
			if (!current()) return;
			if (copyOnly) name = wordCopyName(name, source);
			if (storage) {
				const result = await saveResolvingConflicts({
					storage: (await recovery?.savingTo(storage)) ?? storage,
					bytes,
					meta: {
						...documentSaveMeta(
							name,
							copyOnly || this.startedNew ? 'saveAs' : documentSaveReason(source, name, reason),
						),
						...(copyOnly ? { keepOriginal: true } : {}),
						merge: mergeWordFiles,
						onProgress: (progress) => {
							if (!current()) return;
							this.titleBar.setSaveState(
								'saving',
								saveProgressLabel(progress, (text) => translateUiText(this.titleBar.element, text)),
							);
						},
					},
					host: element,
					locale: () => this.host.locale(),
					isEdited: () => !current() || edited(),
					showCombined: async (version) => {
						if (!(await live?.showStored(version))) await this.host.replaceContent!(version.bytes);
						changes = false;
						edits = live?.edits;
					},
					openLatest: (version) => this.host.reopen!(version.bytes, version.fileName),
					noticeAfter: () => this.signatures.notice,
				});
				if (copyOnly || result.keepOriginal) {
					if (current()) this.setSaveState(edited() ? 'dirty' : previous);
					return;
				}
				name = result.fileName;
			} else {
				downloadBytes(bytes, name);
				if (copyOnly) {
					if (current()) this.setSaveState(edited() ? 'dirty' : previous);
					return;
				}
			}
			if (!current()) return;
			this.fileName = name;
			if (storage) {
				this.startedNew = false;
				recovery?.stored(bytes);
				live?.stored(edited(), storage);
			}
			this.setSaveState(edited() ? 'dirty' : storage ? 'saved' : 'saved-local');
			if (!edited()) acknowledge?.(this.fileName);
		} catch (error) {
			// A failed copy leaves the document's state as it was; a failed Save never reads as saved.
			if (current()) {
				this.setSaveState(edited() || !copyOnly ? 'dirty' : previous);
				this.host.saveFailed?.();
			}
			throw error;
		} finally {
			element.removeEventListener('document-change', changed);
			endSave();
		}
	}

	/** Asks again about what changed while the file picker was open. */
	private pickedMayOpen: (() => Promise<boolean>) | undefined;

	/** Opens from the host's storage when it can open, else shows the file picker. */
	private async open(): Promise<void> {
		// Asked before the file is chosen, as Excel does.
		const mayOpen = await questionBeforeChoosing({
			mayLose: () => this.mayLose,
			version: () => `${this.host.openedFile?.()}/${this.host.revision?.()}`,
			ask: () => this.confirmDiscard('Discard unsaved changes and open another document?'),
		});
		if (!mayOpen) return;
		const storage = this.host.storage?.();
		if (!storage?.open) {
			this.pickedMayOpen = mayOpen;
			return this.fileInput.click();
		}
		const file = await storage.open();
		if (!file || !(await mayOpen())) return;
		await this.host.load(file.bytes, file.fileName);
		this.setSaveState('saved');
	}

	/**
	 * Loads a file chosen in a cloud place, after asking about unsaved changes. It does not announce
	 * `file-command`: the host chose to offer the place. A failed load keeps the File view open and
	 * reports the error.
	 */
	async openCloudFile(file: CloudOpenedFile): Promise<void> {
		if (this.host.customization().fileCommands.has('open')) return;
		if (!(await this.confirmDiscard('Discard unsaved changes and open another document?'))) return;
		try {
			await this.host.load(file.bytes, file.fileName, file);
			this.setSaveState('saved');
			this.closeBackstage();
		} catch (cause) {
			this.host.reportError(cause instanceof Error ? cause : new Error(String(cause)));
		}
	}

	/** Whether another document in this one's place would lose something: a save may still fail. */
	private get mayLose(): boolean {
		return this.isDirty || this.saving;
	}

	/** Whether another document may take this one's place; asks when that would lose something. */
	private async confirmDiscard(question: DiscardQuestion): Promise<boolean> {
		if (!this.mayLose) return true;
		const locale = this.host.locale();
		return confirmDialog({
			title: translate(locale, 'Unsaved changes'),
			message: translate(locale, question),
			confirmLabel: translate(locale, 'Discard'),
			cancelLabel: translate(locale, 'Cancel'),
			tone: 'danger',
			host: this.host.element,
		});
	}

	/** Replaces the document with a blank one, after asking about unsaved changes. */
	private async startBlank(question: DiscardQuestion): Promise<boolean> {
		if (!(await this.confirmDiscard(question))) return false;
		// Before the host hears of the new document: it may save it at once.
		const before = this.startedNew;
		this.startedNew = true;
		try {
			this.host.newDocument();
		} catch (error) {
			this.startedNew = before;
			throw error;
		}
		this.fileName = DEFAULT_FILE_NAME;
		this.setSaveState('saved');
		return true;
	}

	/** The element always holds a document, so Close leaves a blank one and shows File > Home. */
	private async closeDocument(): Promise<void> {
		if (await this.startBlank('Discard unsaved changes and close this document?'))
			this.backstage.open('home');
	}

	private async openSelectedFile(): Promise<void> {
		const file = this.fileInput.files?.[0];
		const mayOpen = this.pickedMayOpen;
		this.pickedMayOpen = undefined;
		if (!file) return;
		try {
			const bytes = new Uint8Array(await file.arrayBuffer());
			if (mayOpen && !(await mayOpen())) return;
			await this.host.load(bytes, file.name, undefined, true);
			this.setSaveState('saved');
		} catch (cause) {
			this.host.reportError(cause instanceof Error ? cause : new Error(String(cause)));
		} finally {
			this.fileInput.value = '';
		}
	}
}
