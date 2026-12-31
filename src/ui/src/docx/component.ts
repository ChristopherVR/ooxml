import { officeUserName, onOfficeProfile } from '../chrome/account-profile';
import type { AccessibilityFollower } from '../chrome/accessibility-host';
import { followDocumentAccessibility } from './accessibility-follow';
import { setInkHidden } from './ink-visibility';
import { releaseDetachedStyles } from '../detached-styles';
import { definer } from '../registry';
import { installOfficeUiThemeFor } from '../theme';
import { applyShellLabels } from './shell-labels';
import { EditorState } from 'prosemirror-state';
import { docxCollaborationStack } from './collaboration-loader';
import type { DocumentModel, ReviewDisplayMode } from 'ooxml-core/docx';
import type { OnlineVideoSearchProvider } from './online-video-search';
import type { WordBuildingBlocksStore } from './building-blocks-shared';
import type { WordFieldFileSource } from './included-files';
import type { signature } from 'ooxml-core/opc';
type PackageSigner = signature.PackageSigner;
import {
	createDocument,
	onDocxChartPainter,
	onDocxDiagramPreview,
	sectionsOf,
} from 'ooxml-core/docx';
import {
	restoreWordDesignEffect,
	wordDesignSeed,
	type WordDesignPreferences,
} from './design-preferences';
import { isOoxmlCryptoError, loadDocument } from 'ooxml-core/docx/load';
import { isPdfBytes } from './file-commands';
import { setRibbonLocale } from './ribbon';
import { closeRibbonOverflow } from './ribbon-overflow';
import { closeRibbonPopover } from './ribbon-popover';
import { closeWordCount } from './word-count-panel';
import { releaseStateCaches } from './state-caches';
import type { CollaborationConfig, ClientReceiveResult, StepBatch } from 'ooxml-core/docx/ui';
import { watchWordAddIns } from './add-in-mount';
import { normalizeEditorLocale } from './localization';
import { clearSaveNotice } from '../files/save-conflicts';
import type { OpenedCloudFile } from './editor-chrome';
import { FileRecovery } from '../files/file-recovery';
import { LiveChanges } from './live-changes';
import type { RecoveryEntry } from '../files/recovery-store';
import type { ContentReplacement } from './replace-content';
import { alertDialog } from '../dialog/message-dialogs';
import { hasEditorStrings, loadEditorStrings, optionText } from './localization-strings';
import {
	applyThemeColors,
	normalizeThemeMode,
	type EditorTheme,
	type EditorThemeMode,
} from 'ooxml-core/docx/ui';
import type { DocxCollaborationOptions } from './collaboration-types';
import { leaveYjs } from './collaboration-room';
import { EditorCore, type LoadedDocument } from './editor-core';
import { buildShell, type ShellApi } from './editor-shell';
import { outgoingModel } from './current-model';
import { renderDocument } from './editor-render';
import { docToModel } from './model-adapter';
import { applyModelEdit } from './apply-model';
import { DocxEditorLifecycle } from './element-lifecycle';
import { refreshDocxWebfonts } from './docx-webfonts';
import { emit, type DocxDocumentLoadDetail, type DocxEditorEventMap } from './events';
import { drawTab } from './draw-loader';
import { hostFontsSettled } from '../fonts/host-fonts';
import {
	DEFAULT_FILE_NAME,
	DEFAULT_REVIEW_AUTHOR,
	DOCX_EDITOR_ATTRIBUTES,
	applyAttribute,
	isDocxEditorAttribute,
	reflectAttribute,
} from './editor-attributes';

/**
 * Typed event overloads. Redeclaring the methods hides the inherited ones, so the standard DOM
 * event map and the string fallback are repeated here.
 */
export interface DocxEditorElement {
	addEventListener<K extends keyof DocxEditorEventMap>(
		type: K,
		listener: (this: DocxEditorElement, event: DocxEditorEventMap[K]) => unknown,
		options?: boolean | AddEventListenerOptions,
	): void;
	addEventListener<K extends keyof HTMLElementEventMap>(
		type: K,
		listener: (this: DocxEditorElement, event: HTMLElementEventMap[K]) => unknown,
		options?: boolean | AddEventListenerOptions,
	): void;
	addEventListener(
		type: string,
		listener: EventListenerOrEventListenerObject,
		options?: boolean | AddEventListenerOptions,
	): void;
	removeEventListener<K extends keyof DocxEditorEventMap>(
		type: K,
		listener: (this: DocxEditorElement, event: DocxEditorEventMap[K]) => unknown,
		options?: boolean | EventListenerOptions,
	): void;
	removeEventListener<K extends keyof HTMLElementEventMap>(
		type: K,
		listener: (this: DocxEditorElement, event: HTMLElementEventMap[K]) => unknown,
		options?: boolean | EventListenerOptions,
	): void;
	removeEventListener(
		type: string,
		listener: EventListenerOrEventListenerObject,
		options?: boolean | EventListenerOptions,
	): void;
}

/** A PDF converted into a document; the converter loads only when a PDF is opened. */
async function openPdf(bytes: Uint8Array): Promise<LoadedDocument> {
	const { convertPdf } = await import('ooxml-core/docx/pdf-convert');
	const converted = await convertPdf(bytes);
	const session = await loadDocument(converted.docx);
	session.model.warnings.unshift(...converted.warnings);
	return { ...session, requiresConversionCopy: true };
}

export class DocxEditorElement extends DocxEditorLifecycle {
	get wordDesignPreferences(): WordDesignPreferences | undefined {
		return this.core.wordDesignPreferences;
	}
	set wordDesignPreferences(value: WordDesignPreferences | undefined) {
		this.core.wordDesignPreferences = value;
		this.core.refreshControls();
	}

	/** Host names of the video sites Insert > Online Video may embed; the command is hidden without any. */
	get onlineVideoHosts(): readonly string[] {
		return this.core.onlineVideoHosts;
	}
	set onlineVideoHosts(value: readonly string[]) {
		this.core.onlineVideoHosts = [...(value ?? [])];
		this.core.refreshControls();
	}

	/**
	 * The host's video search for Insert > Online Video (bring your own, none by default). Only the
	 * words the user searches for are sent to it; `onlineVideoHosts` still decides what may embed.
	 */
	get onlineVideoSearch(): OnlineVideoSearchProvider | undefined {
		return this.core.onlineVideoSearch;
	}
	set onlineVideoSearch(value: OnlineVideoSearchProvider | null | undefined) {
		this.core.onlineVideoSearch = value ?? undefined;
	}

	/**
	 * The host's store for building blocks shared by every document (Word's Building Blocks.dotx).
	 * Without one, Quick Parts are saved only in the document's glossary.
	 */
	get buildingBlocksStore(): WordBuildingBlocksStore | undefined {
		return this.core.buildingBlocks.store;
	}
	set buildingBlocksStore(value: WordBuildingBlocksStore | null | undefined) {
		this.core.buildingBlocks.store = value ?? undefined;
	}

	/**
	 * Opens the files that INCLUDETEXT and INCLUDEPICTURE fields name, for Update Field. The editor
	 * opens none itself: without this function those fields keep their saved result. The names come
	 * from the document, so check each one before reading it.
	 */
	get fieldFileSource(): WordFieldFileSource | undefined {
		return this.core.fieldFileSource;
	}
	set fieldFileSource(value: WordFieldFileSource | null | undefined) {
		this.core.fieldFileSource = value ?? undefined;
		this.core.loadLimits = () => this.limits;
	}

	/**
	 * The host's signing key for Insert > Signature Line > Sign and double-clicking a signature
	 * line: the signer's certificate and a function that signs bytes (Web Crypto, a token, a
	 * server). The editor never reads a certificate store. Without one, signing is unavailable.
	 */
	get documentSigner(): PackageSigner | undefined {
		return this.core.documentSigner;
	}
	set documentSigner(value: PackageSigner | null | undefined) {
		this.core.documentSigner = value ?? undefined;
		this.core.refreshControls();
	}

	/** Attributes mirrored to the editor's public properties. */
	static get observedAttributes(): string[] {
		return [...DOCX_EDITOR_ATTRIBUTES];
	}

	protected readonly core = new EditorCore(this);
	private passwordPrompt: AbortController | undefined;
	private readonly recovery = (this.core.recovery = new FileRecovery('docx', {
		element: this,
		storage: () => this.core.cloudFile?.storage ?? this.storage,
		canRecover: () =>
			!this.core.loading &&
			!this.core.loaded?.encryptedSource &&
			!this.core.readOnly &&
			!this.core.collab.active &&
			!this.core.viewOptions.customization.fileCommands.has('save'),
		dirty: () => this.dirty,
		requiresCopy: () =>
			this.requiresMacroCopy || this.requiresSignatureCopy || this.requiresConversionCopy,
		snapshot: () => this.serializeDocument(true),
		report: (message, failed) => {
			if (failed)
				void alertDialog({
					title: optionText(this.core.locale, 'AutoRecover'),
					message,
					host: this,
				});
		},
		locale: () => this.locale,
		t: (text) => optionText(this.core.locale, text),
	}));
	private readonly live = (this.core.live = new LiveChanges(this.core, {
		save: () => this.saveBytes(),
		snapshot: () => this.serializeDocument(true),
		replace: (bytes, state) => this.showContent(bytes, state),
		limits: () => this.limits,
	}));
	private readonly shellApi: ShellApi = {
		setReadOnly: (readOnly) => {
			this.readOnly = readOnly;
		},
		setDocumentModel: (model) => {
			this.documentModel = model;
		},
		load: (bytes, name, cloud, isPicked) =>
			this.openBytes(bytes, name, cloud, undefined, undefined, false, isPicked),
		replaceContent: (bytes) => this.replaceContent(bytes),
		saveBytes: (kind) => (kind ? this.serializeDocument(false, kind) : this.saveBytes()),
		exportPdf: (options) => this.exportPdf(options),
	};

	/** Internal seams that in-repo tests reach for; not public API. */
	private get view() {
		return this.core.view;
	}
	private get inserts() {
		return this.core.inserts;
	}

	/**
	 * Applies the attribute as it is now: a change made inside another element reaction is reported
	 * late, after newer writes, and its own value would undo them.
	 */
	attributeChangedCallback(name: string) {
		if (name === 'read-only' && this.core.reflectingReadOnly) return;
		if (isDocxEditorAttribute(name)) applyAttribute(this, name, this.getAttribute(name));
	}

	/** Without a name from the host, the User name of File > Options (one for every Office app). */
	private followUserName(name = officeUserName()): void {
		if (!this.hasAttribute('review-author')) this.core.reviewAuthor = name || DEFAULT_REVIEW_AUTHOR;
	}

	get reviewAuthor(): string {
		return this.core.reviewAuthor;
	}
	set reviewAuthor(value: string) {
		if (value) {
			this.core.reviewAuthor = value;
			reflectAttribute(this, 'review-author', value);
			return;
		}
		// No name of the host's: the user's own again.
		this.removeAttribute?.('review-author');
		this.followUserName();
	}

	/** How tracked changes are displayed. Defaults to All Markup (`all`). */
	get reviewDisplay(): ReviewDisplayMode {
		return this.core.reviewDisplayMode;
	}
	set reviewDisplay(value: ReviewDisplayMode) {
		this.core.setReviewDisplay(value);
	}

	/** File name shown in the title bar and used for downloads from the built-in File commands. */
	get fileName(): string {
		const { chrome } = this.core.shell;
		return chrome?.fileName ?? this.core.pendingFileName ?? DEFAULT_FILE_NAME;
	}
	set fileName(value: string) {
		const { chrome } = this.core.shell;
		if (chrome) chrome.fileName = value;
		else this.core.pendingFileName = value;
		reflectAttribute(this, 'file-name', this.fileName);
	}

	/** `light`, `dark`, or `auto` (default, inherits the Office theme, then follows the OS). Reflected to the `theme` attribute. */
	get theme(): EditorThemeMode {
		return this.core.theme;
	}
	set theme(value: EditorThemeMode) {
		const previous = this.core.theme;
		this.core.theme = normalizeThemeMode(value);
		reflectAttribute(this, 'theme', this.core.theme);
		if (this.core.theme !== 'auto') this.setAttribute('data-office-theme', this.core.theme);
		else if (previous !== 'auto' && this.getAttribute('data-office-theme') === previous)
			this.removeAttribute('data-office-theme');
	}
	/** Token overrides applied as inline `--dve-*` custom properties on the host. */
	get themeColors(): Partial<EditorTheme> | undefined {
		return this.core.themeColors;
	}
	set themeColors(value: Partial<EditorTheme> | undefined) {
		this.core.themeColors = value;
		this.core.appliedThemeVars = applyThemeColors(this, this.core.appliedThemeVars, value);
	}

	get locale(): string {
		return this.core.locale;
	}
	set locale(value: string) {
		const { core } = this;
		const { toolbar, searchPanel, review, chrome, canvas, paper } = core.shell;
		const previous = core.locale;
		core.locale = normalizeEditorLocale(value);
		if (core.locale !== previous) core.pages.relayout();
		if (toolbar) setRibbonLocale(toolbar, core.locale);
		searchPanel?.setLocale(core.locale);
		core.parts.render(canvas, paper);
		review?.setLocale(core.locale);
		chrome?.setLocale(core.locale);
		this.live.refresh();
		core.inserts.setLocale(core.locale);
		core.formatDialogs.setLocale(core.locale);
		applyShellLabels(this, paper, core.locale);
		// Redraws the document's decorations, whose marks (section breaks) are in the locale.
		core.view?.updateState(core.view.state);
		core.refreshControls();
		core.collab.presence?.relocalize();
		if (core.collab.yjs && core.view)
			core.view.dispatch(docxCollaborationStack().refreshWordYjsPresence(core.view.state));
		reflectAttribute(this, 'locale', core.locale);
		// Another language's dictionary loads on first use; English shows until it has arrived.
		const asked = core.locale;
		if (!hasEditorStrings(asked))
			void loadEditorStrings(asked).then(
				() => {
					if (this.core.locale === asked) this.locale = asked;
				},
				() => undefined,
			);
	}

	get documentModel() {
		return outgoingModel(this.core, this.core.model);
	}
	set documentModel(value: DocumentModel | null) {
		this.assertDocumentReplaceable();
		const seed = value
			? { model: value, effectName: undefined }
			: wordDesignSeed(createDocument(), this.core.wordDesignPreferences);
		this.replaceDocument(seed.model);
		this.core.shell.chrome?.setSaveState('saved');
		if (this.isConnected) renderDocument(this.core);
		restoreWordDesignEffect(this.core, seed.effectName);
		void refreshDocxWebfonts(this.core);
		this.core.room.resume();
		this.reportLoaded('model');
	}

	/**
	 * Applies `model` to the document shown as one change, where assigning `documentModel`
	 * replaces the document: only the blocks that differ change (one transaction), the selection
	 * is mapped through it, nothing scrolls, the user's own edits stay in the undo history (the
	 * change itself is not in it), `document-change` and `dirty-change` follow as for an edit, and
	 * the print layout keeps its page and zoom. The parts the body does not hold (styles,
	 * numbering, sections, headers and footers, notes, settings) are the new model's. Content
	 * control locks do not apply: the host fills locked controls. Before a document is shown,
	 * while one loads, or when another guard refuses the change (Restrict Editing, a table whose
	 * structure is locked), it does what assigning `documentModel` does. Throws while
	 * collaborating.
	 */
	applyDocumentModel(model: DocumentModel): void {
		const { core } = this;
		if (core.collab.active) throw new Error('Stop collaboration before applying a document model.');
		const back = core.collab.ownMarkup
			? docxCollaborationStack().withKnownLists(model, core.model.numberingCatalog, core.fileLists)
			: model;
		core.collab.addOwnMarkup(back);
		if (core.view && !core.view.isDestroyed && !core.loading && applyModelEdit(core, back)) return;
		this.documentModel = model;
	}

	get readOnly() {
		return this.core.readOnly;
	}
	/** True when the document cannot be edited: this switch, a `viewer` role or `capabilities.edit` off. */
	set readOnly(value: boolean) {
		this.core.readOnly = Boolean(value);
		this.core.applyReadOnly();
	}

	/**
	 * Shares the loaded document in a room while set; `null` leaves (see
	 * `DocxCollaborationOptions`). A document loaded later is shared too: the editor leaves
	 * before it is replaced and rejoins after. With `intent: 'join'` an empty room is never seeded.
	 * Race: with the default `create`, two windows that open one empty room at the same moment both
	 * seed it and the room holds both bodies, so give exactly one window `create` and the others
	 * `join`. A room name is also the Word `documentId`: nothing verifies that every window
	 * loaded the same source package. A viewer `user.role` blocks local edits (advisory).
	 * Leaving keeps the content; a session the editor opened is destroyed, a host `session` is not.
	 */
	get collaboration(): DocxCollaborationOptions | null {
		return this.core.room.wanted ?? null;
	}
	set collaboration(value: DocxCollaborationOptions | null | undefined) {
		this.core.room.want(value ?? undefined);
	}

	private stopAddIns: (() => void) | undefined;
	private stopChartPainter: (() => void) | undefined;
	private stopDiagramPreview: (() => void) | undefined;

	private stopUserName: (() => void) | undefined;
	private accessibility: AccessibilityFollower | undefined;
	private leaving: ReturnType<typeof setTimeout> | undefined;
	private releasingFonts: ReturnType<typeof setTimeout> | undefined;

	connectedCallback() {
		clearTimeout(this.leaving);
		this.leaving = undefined;
		clearTimeout(this.releasingFonts);
		this.releasingFonts = undefined;
		// Back on a page after leaving it: the host fonts it released are registered again.
		void this.core.hostFonts.set(this.core.fontsOption);
		installOfficeUiThemeFor(this);
		if (!this.core.shell.paper && !this.core.loadGeneration && this.core.wordDesignPreferences) {
			const seed = wordDesignSeed(this.core.model, this.core.wordDesignPreferences);
			this.core.model = seed.model;
			restoreWordDesignEffect(this.core, seed.effectName);
		}
		this.followUserName();
		this.stopUserName ??= onOfficeProfile(({ displayName }) => this.followUserName(displayName));
		buildShell(this.core, this.shellApi);
		this.core.vba.mount();
		renderDocument(this.core);
		this.accessibility ??= followDocumentAccessibility(this.core);
		this.recovery.connect();
		if (this.shadowRoot) this.stopAddIns = watchWordAddIns(this.shadowRoot, this.core);
		// A chart that arrived before the chart painter (pasted, or from a collaborator) repaints.
		this.stopChartPainter ??= onDocxChartPainter(() => this.core.repaintDrawings());
		// SmartArt without a saved drawing is drawn on pages once its layout engine has loaded.
		this.stopDiagramPreview ??= onDocxDiagramPreview(() => this.core.pages.relayout());
		this.core.room.resume();
		this.live.sync();
	}

	disconnectedCallback() {
		this.live.stop();
		this.passwordPrompt?.abort();
		this.recovery.disconnect();
		this.stopAddIns?.();
		this.stopUserName?.();
		this.stopUserName = undefined;
		this.accessibility?.detach();
		this.accessibility = undefined;
		this.stopChartPainter?.();
		this.stopChartPainter = undefined;
		this.stopDiagramPreview?.();
		this.stopDiagramPreview = undefined;
		const { core } = this;
		core.vba.dispose();
		core.pages.views.disconnect();
		core.mailings?.disconnect();
		// Open popups listen on the document, which would keep this editor alive.
		closeRibbonPopover(this);
		closeRibbonOverflow(this);
		closeWordCount(this);
		core.shell.contextMenu?.close(false);
		core.readAloud.stop();
		// The host fonts leave the page with the editor; a move between parents keeps them.
		this.releasingFonts ??= setTimeout(() => {
			this.releasingFonts = undefined;
			if (!this.isConnected) void core.hostFonts.set(null);
		});
		core.shell.surfaceNavigation?.();
		delete core.shell.surfaceNavigation;
		core.shell.printStoryEditing?.();
		core.shell.printNoteEditing?.();
		core.shell.textBoxStories?.();
		core.shell.printFloats?.destroy();
		delete core.shell.printFloats;
		drawTab()?.destroyDraw(core);
		core.shell.printEditing?.destroy();
		delete core.shell.printEditing;
		core.shell.printLayout?.disconnect();
		core.collab.presence?.leave();
		// A shared document stays in its room through a move between parents. Still away once this
		// task ends, it leaves until it is back (the session's timers would keep the editor alive).
		if (!core.collab.yjs) core.room.suspend();
		else
			this.leaving ??= setTimeout(() => {
				this.leaving = undefined;
				if (!this.isConnected) core.room.suspend();
			});
		core.detachedState = core.view?.state;
		core.view?.destroy();
		core.view = undefined;
		releaseStateCaches();
		core.imageMedia.release();
		core.shell.chrome?.backstage.destroy();
		releaseDetachedStyles(this);
	}

	async load(input: Uint8Array | ArrayBuffer, fileName?: string): Promise<void> {
		await this.openBytes(input, fileName ?? this.getAttribute('file-name') ?? undefined);
	}

	/**
	 * Shows `bytes`, an edited copy of the open document, as a change of it (see
	 * `ReplaceableContent`): the file keeps its name, storage and recovery data, the selection and
	 * scroll position stay, and the document is left dirty. The undo history starts afresh.
	 */
	async replaceContent(bytes: Uint8Array | ArrayBuffer): Promise<void> {
		await this.showContent(bytes);
	}

	private async showContent(
		bytes: Uint8Array | ArrayBuffer,
		stored?: 'saved' | 'dirty',
	): Promise<void> {
		const { core } = this;
		const { revision, loadGeneration } = core;
		// Loaded on first use: it stays out of the editor's start-up code.
		const { replaceWordContent } = await import('./replace-content');
		await replaceWordContent(
			core,
			{ revision, loadGeneration },
			(replacement) => this.openBytes(bytes, undefined, undefined, undefined, replacement),
			stored,
		);
	}

	/**
	 * Shows the document just signed in place of the one it was made from. It is that same document:
	 * it keeps its cloud file, or stays without a file when File > New started it.
	 */
	async loadSigned(bytes: Uint8Array): Promise<void> {
		// With its name, by which AutoRecover goes on for it.
		const name = this.getAttribute('file-name') ?? undefined;
		await this.openBytes(bytes, name, undefined, undefined, undefined, true);
	}

	private async openBytes(
		input: Uint8Array | ArrayBuffer,
		fileName?: string,
		cloud?: OpenedCloudFile,
		restored?: RecoveryEntry,
		replacement?: ContentReplacement,
		signed = false,
		isPicked = signed && this.live.isPicked,
	): Promise<void> {
		const { core } = this;
		this.assertDocumentReplaceable();
		const restoring = !!restored;
		const protectOriginal =
			restoring &&
			(this.requiresConversionCopy ||
				this.requiresMacroCopy ||
				this.requiresSignatureCopy ||
				!!core.loaded?.vba?.hasProject ||
				!!core.model?.signatures);
		const generation = ++core.loadGeneration;
		let shown = false;
		if (!replacement) this.live.host.loading(core);
		this.passwordPrompt?.abort();
		core.loading = true;
		core.isPageBlocked = !replacement;
		core.readAloud.stop();
		core.refreshControls();
		try {
			const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
			// A PDF is converted to an editable document (loaded on demand), as Word opens one.
			const { limits } = this;
			const parsing = isPdfBytes(bytes)
				? openPdf(bytes)
				: loadDocument(input, limits === undefined ? {} : { limits }).catch(async (error) => {
						if (
							replacement ||
							!isOoxmlCryptoError(error) ||
							error.code !== 'password-required' ||
							!this.isConnected ||
							generation !== core.loadGeneration
						)
							throw error;
						const controller = new AbortController();
						this.passwordPrompt = controller;
						try {
							const { openProtected } = await import('./open-protected');
							return await openProtected(this, bytes, limits, core.locale, controller.signal);
						} finally {
							if (this.passwordPrompt === controller) this.passwordPrompt = undefined;
						}
					});
			// While it parses, the host's `fonts` finish loading, so they are in the page's font set
			// before anything is measured, and then the file's other fonts start downloading (the
			// webfont lookup counts the host's as installed).
			const [session] = await Promise.all([
				parsing,
				hostFontsSettled(core.hostFonts).then(() => {
					if (!isPdfBytes(bytes) && generation === core.loadGeneration)
						core.webfonts.prefetch(this.ownerDocument, input);
				}),
			]);
			if (generation !== core.loadGeneration) return;
			// As PowerPoint does: wait (bounded) for missing fonts' webfonts while loading shows, so
			// the first layout already breaks lines and pages with their metrics.
			await core.webfonts.prepare(this.ownerDocument, session.model);
			if (generation !== core.loadGeneration) return;
			replacement?.begin(session);
			core.imageMedia.release();
			const { cloudFile } = core;
			const { chrome } = core.shell;
			const startedNew = chrome?.startedNew;
			this.replaceDocument(session.model, session, false, !!replacement);
			if (!replacement) this.live.isPicked = isPicked;
			if (signed) {
				if (chrome && startedNew) chrome.startedNew = true;
				core.cloudFile = cloudFile;
				core.reportReadOnly();
			}
			if (session.vba?.hasProject || session.vba?.suspicious)
				core.vba.document(
					{
						bytes: session.convertedVbaPackage ?? (() => bytes),
						suspicious: session.vba.suspicious,
					},
					true,
				);
			if (fileName) this.fileName = fileName;
			if (cloud) {
				core.cloudFile = { storage: cloud.storage, canEdit: cloud.canEdit };
				core.reportReadOnly();
			}
			if (!replacement) core.shell.chrome?.setSaveState('saved');
			if (this.isConnected) renderDocument(core);
			shown = !replacement;
		} catch (cause) {
			const error = cause instanceof Error ? cause : new Error(String(cause));
			if (generation === core.loadGeneration && error.name !== 'AbortError')
				emit(this, 'document-error', error);
			throw error;
		} finally {
			if (generation === core.loadGeneration) {
				core.loading = false;
				core.isPageBlocked = false;
				if (!shown && !replacement) this.live.host.loading();
				core.refreshControls();
				core.room.resume();
			}
		}
		if (generation !== core.loadGeneration) return;
		this.live.sync();
		if (shown) this.reportLoaded(cloud ? 'cloud' : 'file');
		if (!fileName) return;
		this.recovery.opened(
			{
				name: fileName,
				original: input instanceof Uint8Array ? input : new Uint8Array(input),
				protectOriginal: protectOriginal || (restoring && !!core.loaded?.vba?.hasProject),
				restore: (bytes, entry) => this.openBytes(bytes, fileName, cloud, entry),
			},
			restored,
		);
		if (restoring) {
			// Not followed any more, now that it is known for a restored copy.
			this.live.sync();
			core.shell.chrome?.setSaveState('dirty');
			core.notifyChange();
			core.kept = undefined;
		}
	}

	setLoadedDocument(session: LoadedDocument) {
		this.assertDocumentReplaceable();
		this.replaceDocument(session.model, session);
		if (session.vba?.hasProject || session.vba?.suspicious)
			this.core.vba.document(
				{
					bytes: session.convertedVbaPackage ?? (() => session.save(session.model)),
					suspicious: session.vba.suspicious,
				},
				true,
			);
		if (this.isConnected) renderDocument(this.core);
		void refreshDocxWebfonts(this.core);
		this.core.room.resume();
		this.live.sync();
		this.reportLoaded('model');
	}

	/** Join only after loading the authority's matching document snapshot and version. */
	startCollaboration(config: CollaborationConfig): void {
		const { core } = this;
		if (core.collab.active) throw new Error('Stop the current collaboration session first.');
		if (!core.view) throw new Error('Mount and load the document before starting collaboration.');
		if (core.loading) throw new Error('Wait for the document to finish loading.');
		// Written down for everybody alike, so that two people's first page settings are both kept.
		core.model = { ...core.model, sections: sectionsOf(core.model) };
		const read = docToModel(core.view.state.doc, core.model);
		core.collab.start(config, [core.loaded?.model, core.model, read]);
		core.loadGeneration++;
		core.fileGeneration++;
		core.detachedState = undefined;
		renderDocument(core);
		this.live.sync();
	}

	getPendingCollaboration(): StepBatch | null {
		return this.core.pendingCollaboration();
	}

	receiveCollaboration(batch: unknown): ClientReceiveResult['status'] {
		const { collab, view } = this.core;
		if (!collab.client || !view) throw new Error('No mounted collaboration session.');
		const result = collab.client.receive(view.state, batch);
		if (result.status === 'applied') this.core.applyTransaction(result.transaction, true);
		return result.status;
	}

	/** Stopping with pending edits requires an explicit discard of the transport queue. */
	stopCollaboration(discardPending = false): void {
		const { core } = this;
		const state: EditorState | undefined = core.view?.state ?? core.detachedState;
		if (!discardPending && state && core.collab.client?.pendingStepCount(state))
			throw new Error(
				'Acknowledge pending collaboration edits before stopping, or explicitly discard the queue.',
			);
		core.room.stop();
		leaveYjs(core);
		this.live.sync();
	}

	/** `document-load`: the document now shown is ready for the host. */
	private reportLoaded(source: DocxDocumentLoadDetail['source']): void {
		const model = outgoingModel(this.core, this.core.model);
		emit(this, 'document-load', { model, fileName: this.fileName, source });
	}

	private assertDocumentReplaceable() {
		this.core.room.suspend();
		if (this.core.collab.active)
			throw new Error('Stop collaboration before replacing the document.');
	}

	/** Swaps in a new model (and the session that produced it) and invalidates in-flight loads. */
	private replaceDocument(
		model: DocumentModel,
		session?: LoadedDocument,
		bumpGeneration = true,
		sameFile = false,
	) {
		const { core } = this;
		this.passwordPrompt?.abort();
		core.vba.document(
			session?.basicSource ? { basic: 'text', bytes: session.basicSource } : undefined,
		);
		if (!sameFile) {
			core.fileGeneration++;
			core.openedFile++;
			core.mailings?.disconnect();
			delete core.mailings;
			this.removeAttribute('data-highlight-merge-fields');
			this.recovery.reset();
			// Hide Ink belongs to the document it was chosen for.
			setInkHidden(core, false);
		}
		core.readAloud.stop();
		core.detachedState = undefined;
		if (bumpGeneration) core.loadGeneration++;
		if (bumpGeneration) core.loading = core.isPageBlocked = false;
		core.pendingWordDesign = undefined;
		core.loaded = session;
		// The editor puts new parts in the model, not in the parts it has: a copy stays as it was opened.
		core.fileLists = { ...model };
		core.model = model;
		if (core.collab.ownMarkup) docxCollaborationStack().clearLeftOut(this);
		core.collab.ownMarkup = undefined;
		core.collab.drawings = undefined;
		if (!sameFile) {
			core.trackingAtOpen = {
				...(model.trackChanges !== undefined && { trackChanges: model.trackChanges }),
				...(model.trackFormatting !== undefined && { trackFormatting: model.trackFormatting }),
			};
			const signed = model.signatures?.state;
			core.signatureLocked = signed === 'verified' || signed === 'verified-untrusted';
			core.endCloudFile();
			clearSaveNotice(core.shell.chrome?.signatures.notice);
			if (session && core.shell.chrome) core.shell.chrome.startedNew = false;
		}
		core.inserts.reset();
		drawTab()?.resetDraw(core);
		core.formatDialogs.closeAll();
		core.shell.printLayout?.reset();
		if (!sameFile) {
			this.live.closed();
			core.keep();
			core.dirtyState.set(false);
		}
	}
}

declare global {
	interface HTMLElementTagNameMap {
		'docx-editor': DocxEditorElement;
	}
}

const defineDocxEditor = definer('docx-editor', () => DocxEditorElement);

export function registerDocxEditor() {
	// `<office-ui-smartart>` is defined by the first SmartArt node view, with the SmartArt engine.
	defineDocxEditor();
}

registerDocxEditor();
