import type { AccessibilityFollower } from '../chrome/accessibility-host';
import type { LiveChanges } from './live-changes';
import type { FileRecovery } from '../files/file-recovery';
import { syncDesignControls } from './design-ribbon-controls';
import { DEFAULT_FILE_NAME, modifiedStamp } from './editor-attributes';
import { DEFAULT_REVIEW_MARKUP, type ReviewMarkup } from './review-balloons';
import { reviewersOf, syncShowMarkupMenu, toggleReviewMarkup } from './review-markup-controls';
import { alertDialog, confirmDialog } from '../dialog/message-dialogs';
import { ProductVba } from '../vba/product';
import { wordOutputExtension } from './file-commands';
import type { OnlineVideoSearchProvider } from './online-video-search';
import { SharedBuildingBlocks } from './building-blocks-shared';
import type { WordFieldFileSource } from './included-files';
import type { signature } from 'ooxml-core/opc';
import type { DocxDecoration, DocxFieldShading, WordRoomContents } from 'ooxml-core/docx/ui';
type PackageSigner = signature.PackageSigner;
import { bodyImageNodeViews, signatureLineViews } from './body-image-node-views';
import { linkedPictureElement } from './linked-picture';
import { WORD_DESIGN_DEFAULT, type WordDesignPreferences } from './design-preferences';
import { withStyleCatalogs } from './style-catalog-state';
import type { ContextMenu } from './context-menu';
import {
	hasUntrustedVbaProject,
	type CloudFileProvider,
	type DocumentStorage,
} from 'ooxml-core/embedding';
import type { SurfaceHostActions } from './building-blocks-actions';
import type { RibbonAddInTab } from '../ribbon/add-in-tabs';
import { FormatDialogs } from './format-dialogs';
import { isHistoryTransaction } from 'prosemirror-history';
import type { EditorState, Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { ClockFieldDefaults, DocumentModel, DocxLoadLimits } from 'ooxml-core/docx';
import type { ListSource } from 'ooxml-core/docx/shared-lists';
import { createDocument } from 'ooxml-core/docx';
import type { WordProofingCommand } from './proofing';
import { syncInkButton } from './ink-visibility';
import { syncProofingButtons } from './spelling';
import type { loadDocument } from 'ooxml-core/docx/load';
import { drawingsWriter } from './editor-save';
import { refreshEditorControls } from './editor-controls';
import { assignMissingParagraphIds, docToModel } from './model-adapter';
import { currentModel, outgoingModel } from './current-model';
import { modelForAcceptedEdit } from './apply-model';
import type { SearchPanelHandle } from './search-panel';
import { CollaborationSession } from './collaboration-session';
import { roomFor, type DocxRoom } from './collaboration-room';
import {
	forcesTrackChanges,
	repairCollaborativeDocumentIds,
	RESTRUCTURE_TABLE_META,
	separateDuplicateIds,
	isWordYjsRemoteTransaction,
} from 'ooxml-core/docx/ui';
import type { EditorTheme, EditorThemeMode } from 'ooxml-core/docx/ui';
import type { EditorLocale } from './localization';
import { findLocalizedControl, formatPageStatus } from './localization';
import type { PrintEditingBridge } from './print-editing';
import type { PrintFloats } from './print-float-selection';
import type { PrintLayoutController } from './print-layout-view';
import { REMOTE_TRANSACTION_META } from './track-changes-mode';
import type { ReviewDisplayMode } from './review-display';
import type { ReviewController } from './review-controller';
import { ImageMediaCache } from './image-media';
import type { EditorChrome } from './editor-chrome';
import type { InspectorActions } from './document-inspector-apply';
import { dispatchDocumentError, type EditorHost } from './editor-host';
import { PartsController } from './parts-controller';
import { writeHeaderFooter, writeNotes } from './parts-story-writes';
import { PageController } from './page-controller';
import { InsertController } from './insert-controller';
import { emit } from './events';
import { selectionRangeOf } from './text-focus';
import { normalizeReviewDisplay, reflectAttribute } from './editor-attributes';
import { DirtyState } from 'ooxml-core/docx/ui';
import { PageTracker, syncPageState } from './page-sync';
import type { PageNavigator } from './page-navigator';
import type { HeadingNavigator } from './heading-navigator';
import type { DocxChartFormatPane } from './chart-format-pane';
import { HEADER_FOOTER_INPUT, leftOut, locksStories } from 'ooxml-core/docx/ui';
import { LEFT_OUT_MESSAGE } from 'ooxml-core/collab/light';
import { docxCollaborationStack } from './collaboration-loader';
import { newPicturePartName } from './picture-commands';
import { stageWatermarkPicture, watermarkPictureSize } from './watermark-picture';
import { applyViewOptions, ViewOptions } from './view-options';
import { InlineProofing } from './inline-proofing';
import { ReadAloudSession } from './read-aloud-session';
import { DocxWebfonts, replacesTextOnly } from './docx-webfonts';
import { currentSectionIndex } from './section-commands';
import { syncHeaderFooterRibbon } from './header-footer-ribbon';
import { syncSmartArtDesign } from './smartart-design-ribbon';
import { syncMailingsRibbon } from './mailings-ribbon';
import { syncReferencesRibbon } from './references-ribbon';
import { syncTableTab } from './table-tab-context';
import { createHostFonts, type HostFontsOption } from '../fonts/host-fonts';
import type { MailingsController } from './mailings/controller';
import type { MailMergeEmailProvider } from './mailings/email-provider';
import { drawTab } from './draw-loader';
import { insertPartsModule, signedDocumentModule } from './refresh-modules';
import type { MailMergeDataSource } from 'ooxml-core/docx/mail-merge';
import { syncForcedTrackingControls } from './forced-tracking';

export type LoadedDocument = Awaited<ReturnType<typeof loadDocument>>;

/** DOM pieces created by the shell once the element connects. */
export interface ShellParts {
	frame?: HTMLElement;
	vbaNotices?: HTMLElement;
	toolbar?: HTMLElement;
	canvas?: HTMLElement;
	paper?: HTMLElement;
	searchPanel?: SearchPanelHandle;
	review?: ReviewController;
	chrome?: EditorChrome;
	/** File > Options > Accessibility at work; it checks the document while the work pauses. */
	accessibility?: AccessibilityFollower;
	printLayout?: PrintLayoutController;
	printEditing?: PrintEditingBridge;
	/** Detaches in-page header and footer editing. */
	printStoryEditing?: () => void;
	/** Detaches in-page footnote and endnote editing. */
	printNoteEditing?: () => void;
	textBoxStories?: () => void;
	/** Selection frame and gestures for floating pictures on the pages. */
	printFloats?: PrintFloats;
	/** Detaches read-only selection and keyboard navigation of the surface. */
	surfaceNavigation?: () => void;
	navigator?: PageNavigator;
	headings?: HeadingNavigator;
	/** The docked Format pane of the selected chart. */
	chartFormat?: DocxChartFormatPane;
	contextMenu?: ContextMenu;
}

/**
 * Mutable editor state and the controllers that share it. `<docx-editor>` is a thin facade over
 * this object; the shell, render, ribbon and chrome modules take it instead of reaching into the
 * element's private fields.
 */
export class EditorCore {
	readonly vba: ProductVba;
	recovery?: FileRecovery;
	live?: LiveChanges;
	model: DocumentModel = createDocument();
	/** Tabs the host added after Word's own (`ribbonAddIns` of the element). */
	ribbonAddIns: readonly RibbonAddInTab[] = [];
	view?: EditorView | undefined;
	loaded?: LoadedDocument | undefined;
	/** The file or model as it was opened, for its lists: one made since goes into `model` only. */
	fileLists?: ListSource | undefined;

	get requiresMacroCopy(): boolean {
		return (
			!!this.loaded?.requiresMacroCopy ||
			!!this.loaded?.vba?.suspicious ||
			hasUntrustedVbaProject(this.loaded?.vba)
		);
	}

	get requiresSignatureCopy(): boolean {
		return this.vba.removesSignature || !!this.loaded?.model.signatures;
	}

	/** Predict the format for Save As. The serialized package determines the final name. */
	get wordExtension(): NonNullable<LoadedDocument['packageExtension']> {
		const source = this.loaded?.packageExtension;
		const template = source === 'dotx' || source === 'dotm';
		const macros =
			this.vba.hasProjectChanges ||
			(!hasUntrustedVbaProject(this.loaded?.vba) &&
				(source === 'docm' || source === 'dotm' || !!this.loaded?.vba?.macroEnabled));
		return wordOutputExtension(template, macros);
	}
	loadGeneration = 0;
	/**
	 * Counts the documents shown: another file's, or a room's. An edited copy of the open one
	 * (`replaceContent`) is the same file, and one still being read is not shown yet.
	 */
	fileGeneration = 0;
	/** Counts the files opened. Joining a room raises `fileGeneration` but shares the same file. */
	openedFile = 0;
	/** Counts the edits, so content read meanwhile is never shown over one (`replaceContent`). */
	revision = 0;
	/**
	 * The document as it last was somewhere else too: as it was opened or saved, or in the `room` that
	 * was left. Undefined for one that is only here, such as a recovered copy.
	 */
	kept: { revision: number; model: DocumentModel; room?: WordRoomContents } | undefined = {
		revision: 0,
		model: this.model,
	};
	loading = false;
	/**
	 * While another file is read, the page still shown is about to go: its controls are out of
	 * reach, and the password prompt beside it stays usable. Not for `replaceContent`, whose page is
	 * the open document: `inert` would take its focus, and typing there must refuse the new content.
	 */
	get isPageBlocked(): boolean {
		return this.blockedPage;
	}
	set isPageBlocked(value: boolean) {
		this.blockedPage = value;
		this.shell.frame?.toggleAttribute('inert', value);
	}
	private blockedPage = false;
	mailings?: MailingsController;
	mailMergeDataSource?: MailMergeDataSource | undefined;
	emailProvider?: MailMergeEmailProvider | false | undefined;
	/** The host's `readOnly` switch. A collaboration `viewer` role locks the editor on top of it. */
	hostReadOnly = false;
	/** True while `applyReadOnly` writes the `read-only` attribute. */
	reflectingReadOnly = false;
	private shownReadOnly = false;
	private shownHostReadOnly = false;
	/**
	 * Effective: the host's switch, a `viewer` role, or `capabilities.edit` off. Assigning sets
	 * the host's switch only, so nothing that assigns it can lift the other two.
	 */
	get readOnly(): boolean {
		return (
			this.hostReadOnly ||
			this.roleLocked ||
			!this.viewOptions.customization.canEdit ||
			this.cloudFile?.canEdit === false ||
			this.signatureLocked
		);
	}
	set readOnly(value: boolean) {
		this.hostReadOnly = value;
	}
	/** Applies the effective value to the view, controls and attribute. */
	applyReadOnly(): void {
		this.view?.setProps({ editable: () => this.canEditBody() });
		if (this.readOnly) this.parts.closeHeaderFooter(this.shell.canvas, this.shell.paper);
		this.refreshControls();
		// Reflecting the attribute re-enters attributeChangedCallback; that echo must not apply again.
		this.reflectingReadOnly = true;
		try {
			reflectAttribute(this.element, 'read-only', this.hostReadOnly);
		} finally {
			this.reflectingReadOnly = false;
		}
		this.shownReadOnly = this.readOnly;
		this.shownHostReadOnly = this.hostReadOnly;
	}
	/** True while a collaboration `viewer` role holds the editor read-only. */
	get roleLocked(): boolean {
		return this.collab.yjs?.session.role === 'viewer';
	}
	/** Applies the effective value, then reports it when it or the host's switch changed. */
	reportReadOnly(change?: () => void): void {
		const wasReadOnly = this.shownReadOnly;
		const wasHost = this.shownHostReadOnly;
		change?.();
		this.applyReadOnly();
		const readOnly = this.readOnly;
		if (readOnly === wasReadOnly && this.hostReadOnly === wasHost) return;
		emit(this.element, 'readonly-change', {
			readOnly,
			locked: this.roleLocked,
			hostReadOnly: this.hostReadOnly,
		});
	}
	/** Joining or leaving a room can change the role lock: apply it and report a change. */
	roleChanged(): void {
		this.reportReadOnly();
	}
	/** Set before mounting to render only the document surface. */
	surfaceOnly = false;
	/** Host-owned workflows for surface mode (link, find and replace, picture picker). */
	surfaceActions: SurfaceHostActions = {};
	/** Where File > Save and Open go instead of a download and the file picker (`storage`). */
	storage: DocumentStorage | undefined = undefined;
	wordDesignPreferences: WordDesignPreferences | undefined;
	onlineVideoHosts: readonly string[] = [];
	/** The host's video search for Insert > Online Video (bring your own; none by default). */
	onlineVideoSearch: OnlineVideoSearchProvider | undefined = undefined;
	/** Building blocks shared by every document, kept in the host's `buildingBlocksStore`. */
	readonly buildingBlocks = new SharedBuildingBlocks(() => this.refreshControls());
	/** The host's files for INCLUDETEXT and INCLUDEPICTURE; without it no update asks for one. */
	fieldFileSource: WordFieldFileSource | undefined;
	/** The element's `limits`, which hold for the documents its fields include too. */
	loadLimits: () => DocxLoadLimits | undefined = () => undefined;
	/** The host's signing key for Sign (bring your own: a certificate and a sign function). */
	documentSigner: PackageSigner | undefined = undefined;
	/**
	 * A document whose signatures verify opens read-only, as Word opens a signed document; Edit
	 * Anyway lifts it after warning that editing removes the signatures.
	 */
	signatureLocked = false;
	/** The tracking settings of the document as opened, which `forceTrackChanges.restoreOnSave` saves. */
	trackingAtOpen: Pick<DocumentModel, 'trackChanges' | 'trackFormatting'> = {};
	pendingWordDesign: Promise<void> | undefined;
	/** Cloud places File > Open offers next to this device (`fileProviders`). */
	fileProviders: readonly CloudFileProvider[] = [];
	/**
	 * The file opened from a cloud place: its storage replaces `storage` for this document and
	 * `canEdit: false` locks the editor on top of the host's switch. Any other load clears it.
	 */
	cloudFile: { storage: DocumentStorage; canEdit: boolean } | undefined = undefined;
	/** Ends the cloud file (a new document loaded), lifting the lock it held. */
	endCloudFile(): void {
		if (!this.cloudFile) return;
		this.cloudFile = undefined;
		this.reportReadOnly();
	}
	locale: EditorLocale = 'en';
	clockDefaults: ClockFieldDefaults | undefined;
	/** The same field settings for Print Layout, mail merge preview and PDF export. */
	get fieldOptions() {
		return {
			pageReferenceLanguage: this.locale,
			...(this.clockDefaults && { clockDefaults: this.clockDefaults }),
		};
	}
	reviewAuthor = 'Author';
	theme: EditorThemeMode = 'auto';
	themeColors?: Partial<EditorTheme> | undefined;
	appliedThemeVars: string[] = [];
	reviewDisplayMode: ReviewDisplayMode = 'all';
	/** Review > Show Markup: whether formatting is marked and whose changes are. */
	reviewMarkup: ReviewMarkup = DEFAULT_REVIEW_MARKUP;
	detachedState?: EditorState | undefined;
	pendingFileName?: string;
	readonly shell: ShellParts = {};
	readonly collab: CollaborationSession;
	/** The declarative `collaboration` property and the Yjs state reporting. */
	readonly room: DocxRoom;
	readonly inserts: InsertController;
	readonly formatDialogs: FormatDialogs;
	readonly imageMedia: ImageMediaCache;
	readonly host: EditorHost;
	readonly parts: PartsController;
	readonly pages: PageController;
	readonly viewOptions = new ViewOptions();
	/** The marks of the host's proofing services in the text being edited. */
	readonly inlineProofing = new InlineProofing(this);
	/** This editor's Read Aloud playback; the browser's one voice is shared with other editors. */
	readonly readAloud = new ReadAloudSession(this);
	/** The `googleFonts` option and this editor's webfont `<link>`. */
	readonly webfonts = new DocxWebfonts();
	/** The host's `fonts` option, and the faces it registered in this editor's document. */
	fontsOption: HostFontsOption;
	readonly hostFonts = createHostFonts(() => this.element.ownerDocument.fonts);
	readonly dirtyState: DirtyState;
	readonly pageTracker: PageTracker;
	private wordText = '';

	constructor(readonly element: HTMLElement) {
		this.vba = new ProductVba(element, () =>
			element.shadowRoot && this.shell.vbaNotices
				? {
						product: 'word',
						appName: 'Microsoft Word',
						dialogs: element.shadowRoot,
						notices: this.shell.vbaNotices,
						fileName: () =>
							this.shell.chrome?.fileName ?? this.pendingFileName ?? DEFAULT_FILE_NAME,
						locale: () => this.locale,
						readOnly: () => this.readOnly || this.collab.active,
						activeContent: () => this.viewOptions.customizationInput?.activeContent,
						officeHost: async (signal, basic) =>
							(await import('./vba-host')).documentVbaHost(this, signal, basic ? 'writer' : 'word'),
						onChange: () => this.notifyChange(),
						onNotice: (message) => {
							void alertDialog({ host: element, title: 'Microsoft Word', message });
						},
					}
				: null,
		);
		this.dirtyState = new DirtyState((dirty) => {
			if (!dirty) this.keep();
			emit(element, 'dirty-change', dirty);
		});
		this.pageTracker = new PageTracker(element);
		this.collab = new CollaborationSession(element, () => this.view);
		this.room = roomFor(this);
		this.collab.onYjsChange = (session) => this.room.yjsChanged(session);
		this.inserts = new InsertController({
			view: () => this.targetView(),
			model: () => this.model,
			currentModel: () => currentModel(this),
			loadedModel: () => this.loaded?.model,
			bodyView: () => this.view,
			recordsChanges: () => this.recordsChanges(),
			forcesTracking: () => this.viewOptions.customization.forceTrackChanges,
			sharedGlossary: () => this.buildingBlocks.entries(),
			contentWidth: () => this.contentWidth(),
			paper: () => this.shell.paper,
			toolbar: () => this.shell.toolbar,
			reportError: (error) => emit(element, 'document-error', error),
			refresh: () => this.refreshControls(),
			relayout: () => this.pages.relayout(),
			clockDefaults: () => this.clockDefaults,
			fieldFileSource: () => this.fieldFileSource,
			loadLimits: () => this.loadLimits(),
			fileName: () => {
				const name = this.shell.chrome?.fileName;
				return name && name !== DEFAULT_FILE_NAME ? name : undefined;
			},
			userName: () => modifiedStamp(this.reviewAuthor).author,
			sharesCopies: () => this.viewOptions.customization.copyBetweenWindows,
			drawingsWriter: () => drawingsWriter(this),
			newMediaPartName: (contentType) =>
				this.collab.yjs?.media.partName(contentType) ?? newPicturePartName(contentType),
			stageMedia: (name, part) => this.collab.yjs?.media.publish(name, part),
			printedPages: () => {
				const element = this.shell.printLayout?.element;
				return element && this.pages.viewMode === 'print'
					? {
							element,
							pictureUrl: (part, type) => this.imageMedia.urlFor(part, type),
							theme: this.model.theme,
						}
					: undefined;
			},
			printedPage: () => {
				const { printLayout } = this.shell;
				if (!printLayout || this.pages.viewMode !== 'print') return undefined;
				const body = this.targetView() === this.view ? this.view : undefined;
				return {
					pageOf: printLayout.pageOf,
					...(body && { section: currentSectionIndex(body, this.model) }),
				};
			},
			applyMargins: (margins) => this.pages.applyMargins(margins),
			stories: {
				view: () => this.view,
				model: () => this.model,
				canEditStories: () => this.host.canEditOutsideBody(),
				closeStory: () => this.parts.closeOpenStory(false),
				writes: { headerFooter: writeHeaderFooter, notes: writeNotes },
			},
			mediaBytes: (name) =>
				this.collab.yjs?.media.get(name)?.bytes ?? this.inserts.media(name, this.loaded?.media),
		});
		this.formatDialogs = new FormatDialogs({
			view: () => this.targetView(),
			reportError: (error) => emit(element, 'document-error', error),
			insertPicture: (file) => this.inserts.insertPictureFile(file),
			reviewView: () => this.view,
			historyView: () => (this.parts.usesBodyHistory() ? this.view : this.targetView()),
			model: () => this.model,
			recordsChanges: () => this.recordsChanges(),
			canDefineList: () => !this.readOnly && !this.collab.active,
			theme: () => this.model.theme,
			fontFamilies: () => this.viewOptions.customization.fontFamilies,
			zoom: {
				percent: () => Math.round(this.pages.zoom * 100),
				setPercent: (percent) => this.pages.setZoom(percent),
				fitPercent: (mode) => this.pages.measureFit(mode) ?? 100,
				fit: (mode) => this.pages.zoomTo(mode),
			},
			pageSetup: {
				section: () => this.pages.currentSection(),
				canEdit: () => this.host.canEditOutsideBody(),
				apply: (values) => this.pages.applyPageSetupValues(values),
			},
			lineNumbers: {
				section: () => this.pages.currentSection(),
				canEdit: () => this.host.canEditOutsideBody(),
				apply: (settings) => this.pages.applyLineNumberSettings(settings),
			},
			watermark: {
				current: () => this.pages.currentWatermark(),
				canEdit: () => this.host.canEditOutsideBody(),
				apply: (spec) => this.pages.applyWatermark(spec),
				stagePicture: (file) =>
					stageWatermarkPicture(
						file,
						(contentType) =>
							this.collab.yjs?.media.partName(contentType) ?? newPicturePartName(contentType),
						(name, part) => {
							this.inserts.pendingMedia.set(name, part);
							this.collab.yjs?.media.publish(name, part);
						},
					),
				pictureSize: (partName, contentType) =>
					watermarkPictureSize(this.inserts.media(partName, this.loaded?.media), contentType),
				textArea: () => {
					const { width, height, marginLeft, marginRight, marginTop, marginBottom } =
						this.model.page;
					return {
						widthPt: (width - marginLeft - marginRight) * 0.75,
						heightPt: (height - marginTop - marginBottom) * 0.75,
					};
				},
				reportError: (cause) => dispatchDocumentError(element, cause),
			},
			convertNotes: {
				counts: () => ({
					footnotes: this.model.footnotes?.length ?? 0,
					endnotes: this.model.endnotes?.length ?? 0,
				}),
				canEdit: () => this.host.canEditOutsideBody(),
				apply: (conversion) => this.parts.convertNotes(conversion),
			},
			pageBorders: {
				section: () => this.pages.currentSection(),
				canEdit: () => this.host.canEditOutsideBody(),
				apply: (borders) => this.pages.applyPageBorders(borders),
			},
			columns: {
				section: () => this.pages.currentSection(),
				canEdit: () => this.host.canEditOutsideBody(),
				apply: (columns, footnoteColumns) => this.pages.applyColumns(columns, footnoteColumns),
			},
			bookmarks: async () => (await import('./story-bookmarks')).bookmarkStories(this),
			inspector: () => this.inspector(),
			formattingRestrictions: {
				canEdit: () => this.host.canEditOutsideBody() && !this.model.protection?.enforced,
				store: (changes) => {
					this.model = { ...this.model, ...changes };
					this.markEditedOutsideBody();
					this.refreshControls();
				},
			},
			restrictEditing: {
				protection: () => this.model.protection,
				apply: (protection) => this.applyProtection(protection),
				user: () => this.viewOptions.customization.protectionUser,
				highlight: () => this.highlightEditableRegions,
				setHighlight: (on) => {
					this.highlightEditableRegions = on;
					this.view?.dispatch(this.view.state.tr.setMeta('docx-protection', true));
				},
			},
		});
		this.imageMedia = new ImageMediaCache(
			(partName) =>
				this.collab.yjs?.media.get(partName)?.bytes ??
				this.inserts.media(partName, this.loaded?.media),
			(picture, frame) =>
				linkedPictureElement(picture, frame, {
					allowed: this.viewOptions.customization.allowExternalContent,
					locale: this.locale,
				}),
		);
		this.host = {
			element,
			view: () => this.view,
			model: () => this.model,
			setModel: (model) => {
				this.model = model;
			},
			locale: () => this.locale,
			// A document protected for forms lets only its body's fields change, as in Word.
			canEditOutsideBody: () => this.canEditBody() && !locksStories(this.model.protection),
			edited: () => this.markEditedOutsideBody(),
			reportError: (cause) => dispatchDocumentError(element, cause),
		};
		this.parts = new PartsController({
			...this.host,
			reviewDisplayMode: () => this.reviewDisplayMode,
			savedModel: () => this.loaded?.model,
			tracksChanges: () => this.recordsChanges(),
			forcesTracking: () => this.viewOptions.customization.forceTrackChanges,
			reviewAuthor: () => this.reviewAuthor,
			protectionUser: () => this.viewOptions.customization.protectionUser,
			canEditExceptions: () => !this.readOnly && !this.collab.active,
			revisionIds: () => this.collab.ids,
			images: () => this.imageMedia,
			signatureLines: signatureLineViews(this),
			plugins: () => [...this.inserts.plugins(), this.inlineProofing.plugin('story')],
			sectionIndex: () => (this.view ? currentSectionIndex(this.view, this.model) : 0),
			refreshControls: () => this.refreshControls(),
			keepOpenWithin: () => [
				this.shell.toolbar,
				this.shell.searchPanel?.element,
				// Its commands act on the open story, a right-clicked picture of it for one.
				this.shell.contextMenu?.element,
				this.inserts.linkDialog.element,
				this.inserts.pictureDialog.element,
				this.inserts.compressDialog.element,
				this.inserts.lookDialog.element,
				this.inserts.removalDialog.element,
				this.inserts.smartArt.dialog.element,
				this.inserts.smartArt.pane,
				...this.formatDialogs.elements,
				// The Accessibility and Selection panes and the drawing dialogs work on an open story.
				...(this.element.shadowRoot?.querySelectorAll(
					'.dve-selection-pane, .dve-arrange-dialog, .dve-wrap-points',
				) ?? []),
			],
		});
		this.pages = new PageController({
			...this.host,
			paper: () => this.shell.paper,
			toolbar: () => this.shell.toolbar,
			statusBar: () => this.shell.chrome?.statusBar,
			printLayout: () => this.shell.printLayout,
			printEditing: (active) => this.shell.printEditing?.setActive(active),
			beforeViewChange: () => {
				this.mailings?.stopPreview();
				if (this.parts.activeView())
					this.parts.closeHeaderFooter(this.shell.canvas, this.shell.paper);
			},
			configureRibbon: () => applyViewOptions(this),
			refreshEditable: () => this.view?.setProps({ editable: () => this.canEditBody() }),
			refreshControls: () => this.refreshControls(),
			zoomed: () => this.inserts.syncRuler(),
			reviewAuthor: () => this.reviewAuthor,
			collaborating: () => this.collab.active,
			revisionIds: () => this.collab.ids,
			forcesTracking: () => this.viewOptions.customization.forceTrackChanges,
		});
	}

	/**
	 * Whether edits are recorded as tracked changes: the document's setting, tracked-changes
	 * protection or `customization.forceTrackChanges`. The last holds whatever the document or a
	 * collaboration room says, so a peer turning the room's setting off does not stop this editor.
	 */
	recordsChanges(): boolean {
		return (
			Boolean(this.model.trackChanges) ||
			forcesTrackChanges(this.model.protection) ||
			this.viewOptions.customization.forceTrackChanges
		);
	}

	/** File > Options > Display, Update fields before printing: run before printing and PDF export. */
	async updateFieldsBeforePrint(): Promise<void> {
		const view = this.view;
		if (this.viewOptions.updateFieldsBeforePrint && view?.editable && !this.readOnly)
			await this.inserts.updateFields(view);
	}

	contentWidth(): number {
		return this.model.page.width - this.model.page.marginLeft - this.model.page.marginRight;
	}

	setReviewDisplay(value: ReviewDisplayMode): void {
		const mode = normalizeReviewDisplay(value);
		const changed = mode !== this.reviewDisplayMode;
		this.reviewDisplayMode = mode;
		reflectAttribute(this.element, 'review-display', mode);
		if (!changed) return;
		if (this.view) this.view.dispatch(this.view.state.tr.setMeta('addToHistory', false));
		this.parts.refreshReviewDisplay();
		this.pages.relayout();
	}

	/** Toggles a Show Markup item (`formatting`, `all-reviewers` or `author:<name>`). */
	setReviewMarkup(value: string): void {
		this.reviewMarkup = toggleReviewMarkup(
			this.reviewMarkup,
			value,
			this.view ? reviewersOf(this.view) : [],
		);
		if (this.view) this.view.dispatch(this.view.state.tr.setMeta('addToHistory', false));
		this.pages.relayout();
		this.refreshControls();
	}

	/** Draws the pictures and charts again: the chart painter loaded, or linked pictures may be shown. */
	repaintDrawings(): void {
		this.view?.setProps({ nodeViews: bodyImageNodeViews(this) });
		this.pages.relayout();
	}

	/** Review > Restrict Editing > Highlight the regions I can edit. */
	highlightEditableRegions = true;

	/** Each body field is one unit whose result cannot be edited (`atomicFields`). */
	atomicFields = false;

	/** Run formatting may change inside content-locked controls (`contentLockAllowsFormatting`). */
	contentLockAllowsFormatting = false;

	/** Print Layout shades the controls the reader can type in (`highlightEditableControls`). */
	highlightEditableControls = false;

	/** Print Layout shades fields: never, those the selection touches, or all (`fieldShading`). */
	fieldShading: DocxFieldShading = 'never';

	/** Classes Print Layout draws over a host's targets (`decorations`). */
	decorations: readonly DocxDecoration[] = [];

	/** Starts or stops Review > Restrict Editing; saving writes it to settings.xml. */
	applyProtection(protection: DocumentModel['protection']): void {
		const { protection: _previous, ...rest } = this.model;
		this.model = protection ? { ...rest, protection } : rest;
		if (locksStories(protection) && this.parts.activeView())
			this.parts.closeHeaderFooter(this.shell.canvas, this.shell.paper);
		// Redraw the editable regions, and the ribbon's disabled commands.
		this.view?.dispatch(this.view.state.tr.setMeta('docx-protection', true));
		this.markEditedOutsideBody();
		this.refreshControls();
	}

	canEditBody(): boolean {
		return (
			this.pages?.viewMode !== 'read' &&
			!this.readOnly &&
			(!this.collab.yjs || this.collab.yjs.session.canWrite())
		);
	}

	/** For commands that rebuild parts of the document at once, which co-authors would lose text by. */
	canEditAlone(): boolean {
		return !this.collab.active && this.host.canEditOutsideBody();
	}

	/** What File > Info > Inspect Document removes and allows. */
	async inspector(): Promise<InspectorActions> {
		return (await import('./document-inspector-apply')).inspectorActions({
			view: () => this.view,
			model: () => this.model,
			canEdit: () => this.canEditAlone(),
			reportError: (cause) => dispatchDocumentError(this.element, cause),
		});
	}

	/** Opens a proofing dialog over the host's services; the text goes nowhere else. */
	runProofing(command: WordProofingCommand): void {
		const generation = this.loadGeneration;
		void import('./proofing')
			.then(({ runProofing }) => {
				if (generation === this.loadGeneration && this.element.isConnected)
					runProofing(this, command);
			})
			.catch((error: unknown) => this.host.reportError(error));
	}

	/** The ribbon acts on an open header/footer/note editor, otherwise on the main text. */
	targetView(): EditorView | undefined {
		return this.parts.activeView() ?? this.view;
	}

	/** Notes that the document as it is now is somewhere else too (`kept`). */
	keep(room?: WordRoomContents): void {
		this.kept = { revision: this.revision, model: { ...this.model }, ...(room && { room }) };
	}

	notifyChange(): void {
		this.revision++;
		this.live?.edited();
		this.dirtyState.set(true);
		emit(this.element, 'document-change', outgoingModel(this, this.model));
	}

	/** What is shown now is a stored version of the open file; `dirty`: with edits left to save. */
	notifyStored(state: 'saved' | 'dirty'): void {
		this.revision++;
		this.shell.chrome?.setSaveState(state);
		if (state === 'saved') this.keep();
		emit(this.element, 'document-change', outgoingModel(this, this.model));
	}

	markEditedOutsideBody(): void {
		this.shell.chrome?.setSaveState('dirty');
		this.pages.relayout();
		this.notifyChange();
	}

	scheduleCollaborationSend(): void {
		this.collab.scheduleSend(() => this.pendingCollaboration());
	}

	pendingCollaboration() {
		const state = this.view?.state ?? this.detachedState;
		return state && this.collab.client ? this.collab.client.createPendingBatch(state) : null;
	}

	private separatingIds = false;

	/** Two people's copies of one moved paragraph get different ids, once their change is in. */
	private separateIdsLater(): void {
		if (this.separatingIds || !this.collab.yjs || this.readOnly) return;
		this.separatingIds = true;
		queueMicrotask(() => {
			this.separatingIds = false;
			const view = this.view;
			if (!view || view.isDestroyed || !this.collab.yjs || this.readOnly) return;
			const separated = separateDuplicateIds(view.state);
			if (separated) view.dispatch(separated.setMeta(RESTRUCTURE_TABLE_META, true));
		});
	}

	/** What was left out before now (loading a file counts too), and the session that was told so. */
	private leftOutSeen: number | undefined;
	private leftOutReported: unknown;

	/** `stored`: what is shown is a version of the open file, and whether edits are left to save. */
	applyTransaction(transaction: Transaction, remote = false, stored?: 'saved' | 'dirty'): void {
		const view = this.view;
		if (!view || view.isDestroyed) return;
		remote ||= Boolean(this.collab.yjs && isWordYjsRemoteTransaction(transaction));
		if (this.collab.yjs && this.readOnly && transaction.docChanged && !remote) {
			view.updateState(view.state);
			return;
		}
		if (remote) transaction.setMeta(REMOTE_TRANSACTION_META, true);
		this.leftOutSeen ??= leftOut.count;
		const previousDoc = view.state.doc;
		const previousParts = view.state.doc.attrs.sectionParts;
		const previousNotes = view.state.doc.attrs.noteParts;
		const previousComments = view.state.doc.attrs.commentThreads;
		const result = view.state.applyTransaction(transaction);
		const applied = result.state;
		const docChanged = !applied.doc.eq(view.state.doc);
		remote ||= Boolean(
			this.collab.yjs &&
			!transaction.docChanged &&
			result.transactions.some(isWordYjsRemoteTransaction),
		);
		if (applied === view.state) {
			view.updateState(applied);
			return;
		}
		const repaired =
			remote || !docChanged
				? null
				: this.collab.active
					? repairCollaborativeDocumentIds(
							applied,
							this.collab.client?.clientId ?? String(this.collab.yjs!.session.clientId),
							this.collab.ids,
							{
								doc: previousDoc,
								undone: isHistoryTransaction(transaction),
								maps: result.transactions.flatMap(({ mapping }) => mapping.maps),
							},
						)
					: assignMissingParagraphIds(applied, result.transactions);
		// The paragraphs a paste or merge put in a table with merged cells need their names too.
		repaired?.setMeta(RESTRUCTURE_TABLE_META, true);
		// It belongs to the edit, also in the history: after an undo, an edit of its own would take
		// away what is left to redo, and undone alone it would leave an id twice.
		repaired?.setMeta('appendedTransaction', transaction);
		const next = repaired ? applied.apply(repaired) : applied;
		// Filter the edit against the mounted protection rules, then retain the incoming model's
		// non-body parts as the basis for conversion.
		const incomingModel = modelForAcceptedEdit(transaction);
		if (incomingModel) this.model = incomingModel;
		const attrs = this.collab.shared
			? docxCollaborationStack().sharedSettings.soundSettings(next.doc.attrs, this.model)
			: next.doc.attrs;
		const stylesChanged = previousDoc.attrs.styleCatalogs !== next.doc.attrs.styleCatalogs;
		if (stylesChanged) this.model = withStyleCatalogs(this.model, { attrs });
		const themeChanged = previousDoc.attrs.documentTheme !== next.doc.attrs.documentTheme;
		if (themeChanged) {
			const { theme: _old, ...rest } = this.model;
			const theme: DocumentModel['theme'] | null = attrs.documentTheme;
			this.model = theme ? { ...rest, theme } : rest;
		}
		view.updateState(next);
		if (themeChanged) view.setProps({ nodeViews: bodyImageNodeViews(this) });
		if (docChanged && remote) this.separateIdsLater();
		if (docChanged) {
			this.readAloud.documentEdited();
			const before = this.model;
			this.model = docToModel(view.state.doc, before, previousDoc, this.collab.shared);
			// An undo of this user comes back from the room too: what it restores counts as their own.
			const theirs = remote && !transaction.getMeta('y-sync$')?.isUndoRedoOperation;
			this.collab.drawings?.[theirs ? 'received' : 'edited'](before, this.model);
			// Text edits wait for a pause; a picked font, style or theme is requested at once.
			this.webfonts.refreshAfterEdit(
				this.element.ownerDocument,
				() => (this.element.isConnected ? this.model : undefined),
				stylesChanged || themeChanged || !replacesTextOnly(result.transactions),
			);
			if (previousComments !== view.state.doc.attrs.commentThreads)
				this.shell.review?.commentsPanel.refresh();
			this.pages.refreshPageStyles();
			this.pages.relayout();
			if (stylesChanged || themeChanged) this.parts.refreshReviewDisplay();
			if (!stored && !transaction.getMeta(WORD_DESIGN_DEFAULT)) {
				this.shell.chrome?.setSaveState('dirty');
				this.notifyChange();
			}
			if (
				(previousParts !== view.state.doc.attrs.sectionParts ||
					previousNotes !== view.state.doc.attrs.noteParts) &&
				!transaction.getMeta(HEADER_FOOTER_INPUT)
			)
				if (remote || this.parts.openOnPage)
					this.parts.showChanges(this.shell.canvas, this.shell.paper);
				else this.parts.render(this.shell.canvas, this.shell.paper, true);
		}
		if (stored) this.notifyStored(stored);
		this.refreshControls();
		if (remote && leftOut.count > this.leftOutSeen && this.leftOutReported !== this.collab.ids) {
			this.leftOutReported = this.collab.ids;
			docxCollaborationStack().reportLeftOut(this, [LEFT_OUT_MESSAGE]);
		}
		this.leftOutSeen = leftOut.count;
		if (docChanged || remote) this.scheduleCollaborationSend();
		if (docChanged || transaction.selectionSet || remote) this.collab.presence?.schedule();
		if (docChanged || transaction.selectionSet) this.reportSelection();
	}

	private reportedSelection = '';

	/** `selection-change` when the body selection's automation positions or text changed. */
	private reportSelection(): void {
		const range = selectionRangeOf(this);
		const key = JSON.stringify(range);
		if (key === this.reportedSelection) return;
		this.reportedSelection = key;
		emit(this.element, 'selection-change', range);
	}

	private reportedMode = '';

	/**
	 * `mode-change` when the editing mode or the document view changed. The first state is only
	 * recorded once a document is shown: the event reports changes, not the editor's start.
	 */
	private reportMode(): void {
		if (!this.view) return;
		const detail = {
			mode: this.readOnly ? ('view' as const) : ('edit' as const),
			view: this.pages.views.active,
		};
		const key = `${detail.mode}:${detail.view}`;
		if (key === this.reportedMode) return;
		const first = !this.reportedMode;
		this.reportedMode = key;
		if (!first) emit(this.element, 'mode-change', detail);
	}

	refreshControls(): void {
		if (this.mailings?.state.preview && !this.canEditAlone()) this.mailings.stopPreview();
		this.reportMode();
		this.element.dispatchEvent(new CustomEvent('editor-state-change'));
		this.parts.syncSection(this.shell.canvas, this.shell.paper);
		this.shell.headings?.sync(this.locale);
		if (this.shell.toolbar)
			findLocalizedControl(this.shell.toolbar, 'Navigation pane')?.setAttribute(
				'aria-pressed',
				String(this.shell.headings?.isOpen ?? false),
			);
		const { searchPanel, printLayout, review, chrome, toolbar } = this.shell;
		const reviewDisplay = toolbar?.querySelector<HTMLSelectElement>(
			'[data-review-display-control]',
		);
		if (reviewDisplay) reviewDisplay.value = this.reviewDisplayMode;
		if (toolbar && this.view)
			syncShowMarkupMenu(toolbar, reviewersOf(this.view), this.reviewMarkup);
		searchPanel?.refresh();
		if (this.signatureLocked || this.model.signatures)
			void signedDocumentModule().then((m) => m.syncSignedDocumentBar(this, confirmDialog));
		this.shell.chartFormat?.refresh();
		// The open pane follows the caret's thread and whether a selection can take a comment.
		if (review?.commentsOpen) review.commentsPanel.refresh();
		if (this.pages.viewMode === 'print') {
			printLayout?.refreshCurrentPage(false);
			this.shell.printEditing?.refresh();
			this.shell.printFloats?.refresh();
		}
		const status = refreshEditorControls(
			toolbar,
			this.targetView(),
			this.model,
			!this.canEditBody(),
			this.collab.active,
			this.locale,
			this.element.lang,
			this.pages.viewMode === 'print' ? printLayout?.pageStatus() : null,
			Boolean(review?.commentsOpen),
			this.canEditBody() && (!this.collab.active || Boolean(this.collab.yjs?.sharedComments)),
			this.targetView() === this.view &&
				this.canEditBody() &&
				!this.collab.active &&
				!this.model.protection?.enforced &&
				!this.viewOptions.customization.forceTrackChanges,
			this.pages.viewMode === 'print',
			{ policy: this.viewOptions.customization.revisions, author: this.reviewAuthor },
		);
		this.inserts.syncRuler();
		if (toolbar) syncProofingButtons(toolbar, this.viewOptions.customization.proofing, this.locale);
		syncInkButton(this);
		if (toolbar) syncDesignControls(this, toolbar);
		if (
			toolbar &&
			(this.model.glossary?.length ||
				this.buildingBlocks.entries().length ||
				this.onlineVideoHosts.length ||
				toolbar.querySelector('[data-insert-parts]'))
		)
			void insertPartsModule().then((m) =>
				m.syncInsertParts(
					toolbar,
					this.model.glossary,
					this.onlineVideoHosts,
					this.buildingBlocks.entries(),
					Boolean(this.documentSigner) && !this.collab.active,
				),
			);
		drawTab()?.syncDraw(this);
		syncMailingsRibbon(this);
		syncReferencesRibbon(this);
		syncTableTab(this);
		if (toolbar)
			syncForcedTrackingControls(toolbar, this.viewOptions.customization.forceTrackChanges);
		this.inserts.smartArt.sync();
		this.inserts.equations.sync();
		const target = this.targetView();
		if (toolbar && target)
			syncSmartArtDesign(
				toolbar,
				target.state,
				target.editable && this.canEditBody(),
				this.inserts.smartArt.textPaneOpen,
			);
		if (status) {
			this.wordText = status.wordText;
			chrome?.refresh(status.pageText, status.wordText);
		}
		this.shell.accessibility?.touch();
		this.pages.syncControls();
		this.pages.views.sync();
		if (toolbar)
			syncHeaderFooterRibbon(
				toolbar,
				this.parts.headerFooterContext(),
				this.model,
				this.host.canEditOutsideBody(),
			);
		syncPageState(this);
		chrome?.ribbonActions.setCommentsOpen(Boolean(review?.commentsOpen));
		if (toolbar) review?.syncCommentControls(toolbar);
	}

	/** Scrolling only changes page state, never formatting controls or document statistics. */
	refreshPageStatus(): void {
		const { printLayout, printEditing, chrome } = this.shell;
		printLayout?.refreshCurrentPage();
		printEditing?.refresh();
		const status = printLayout?.pageStatus();
		if (status)
			chrome?.statusBar.setPageAndWords(
				formatPageStatus(this.locale, status.current, status.total),
				this.wordText,
			);
		syncPageState(this);
		// A custom page control follows scrolling; the full editor has no listener for it.
		if (this.surfaceOnly) this.element.dispatchEvent(new CustomEvent('editor-state-change'));
	}
}
