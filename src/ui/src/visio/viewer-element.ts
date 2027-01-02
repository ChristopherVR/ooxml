import type { VisioDocument, VisioEdit, VisioPackageLimits } from 'ooxml-core/visio';
import type { VsdxSource, VisioShapeSelection } from 'ooxml-core/visio/ui';
import { assertLoadSize, createWorkerParser } from './worker-parser';
import { createWorkerEditor } from './worker-editor';
import { ViewerController, type ViewerState } from './controller';
import { selectedShape } from './shape-inspector';
import { omissionsOf, renderPage } from './render-svg';
import { PROTECTED_SHAPE_MESSAGE, wireViewerInputs } from './viewer-input';
import accessibilityModes from '../chrome/accessibility-modes.css?raw';
import { giveFeedback, type AccessibilityFollower } from '../chrome/accessibility-host';
import { followDrawingAccessibility } from './viewer-accessibility-follow';
import { viewerStyles } from './styles';
import { canvasAndRibbonStyles, visioThemeAliases } from './styles/index';
import { releaseDetachedStyles } from '../detached-styles';
import { defineOnce } from '../registry';
import { installOfficeUiThemeFor } from '../theme';
import { ViewerTheme, inDarkOfficeTheme } from './viewer-theme';
import {
	normalizeVisioThemeMode,
	visioOutputDocument,
	type VisioThemeColors,
	type VisioThemeMode,
} from 'ooxml-core/visio/ui';
import {
	RIBBON_PANELS_BUILT,
	buildRibbonPanels,
	createRibbon,
	type RibbonPanelsBuiltEvent,
	watchRibbonPanels,
} from './ribbon';
import { prepareRibbonMenus, prepareRibbonPanels } from './viewer-ribbon-panels';
import {
	RIBBON_MENUS_BUILT,
	buildAllMenuContent,
	type RibbonMenusBuiltEvent,
} from './ribbon-menu-content';
import { onVisioChartPainter, PENDING_PAINT } from './chart-painter';
import { wireInlineGalleries } from './ribbon-inline-galleries';
import { syncRibbonAddIns, type RibbonAddInTab } from '../ribbon/add-in-tabs';
import { commandRow } from './ribbon-parts';
import { applyKeyTips } from './ribbon-keytips';
import { attachKeyTips } from '../controls-chrome';
import { createPageTabs, createStatusBar, statusLanguage } from './status-bar';
import { clearSaveNotice } from '../files/save-conflicts';
import { clearNoticeBar, showNoticeBar } from '../notices/notice-bar';
import { createSignatureChrome, type SignatureChrome } from '../notices/signature-chrome';
import { createTitleBar, renderTitleBar } from './title-bar';
import { localizeRibbon, localizeWording } from './ribbon-localize';
import { wirePageTabMenu } from './viewer-page-tab-menu';
import { applyScreenTips, restoreScreenTips } from './viewer-screen-tips';
import { CUSTOMIZABLE_TABS, DEFAULT_BEHAVIOUR, type VisioBehaviour } from './viewer-behaviour';
import { wireRibbonOverflow } from './ribbon-overflow';
import { renderContextualTabs } from './viewer-contextual-tabs';
import { wireRibbonTabCue } from './ribbon-tab-cue';
import { createFindBar, renderFindBar, wireFindBar, type FindBar } from './viewer-search';
import { ViewerReplace } from './viewer-replace';
import { fitZoom } from './viewer-fit';
import {
	createShapesStrip,
	createShapesWindow,
	setShapesLocale,
	setShapesStripLocale,
} from './shapes-window';
import { createBackstage, type BackstagePage } from './backstage';
import type { CreateVsdxOptions } from 'ooxml-core/visio';
import type { GoogleFontsOption } from 'ooxml-core/text';
import { ViewerWebfonts } from './viewer-webfonts';
import { ViewerHostFonts } from './viewer-host-fonts';
import { onFontSetChange, type HostFontsOption } from '../fonts/host-fonts';
import { fontDownloadLock } from '../fonts/font-download-policy';
import type { VisioTemplateId } from 'ooxml-core/visio/ui';
import { ViewerBackstage } from './viewer-backstage';
import { applyRibbonLayout, clearTabNames, shownTabs } from './viewer-ribbon-layout';
import type { ViewerPointerGestures } from './viewer-pointer-gestures';
import { createSizePosition, ViewerSizePosition } from './viewer-size-position';
import { ViewerInlineSize } from './viewer-inline-size';
import { createContextMenus, wireContextMenus } from './viewer-context-menu';
import { syncShapeActions } from './viewer-shape-actions';
import {
	applyVisioCommandVisibility,
	quickAccessShown,
	syncVisioHostMenu,
	ViewerCustomizationState,
	visioActionBlocked,
} from './viewer-customization';
import type { VisioCustomization } from 'ooxml-core/visio/ui';
import { ViewerMiniToolbar } from './viewer-mini-toolbar';
import { ViewerLivePreview } from './viewer-live-preview';
import {
	ViewerAutoRecover,
	indexedDbRecoveryStore,
	storageRecoveryStore,
} from './viewer-autorecover';
import {
	hasVisioRibbonStrings,
	loadVisioRibbonStrings,
	normalizeVisioLocale,
	translateRibbonText,
} from './ribbon-locale';
import {
	documentSaveReason,
	type CloudFileProvider,
	type CloudOpenedFile,
	type DocumentStorage,
} from 'ooxml-core/embedding';
import { announceFileCommand, drawingSaveMeta, storageFileName } from './viewer-file-commands';
import { isSameLive, ViewerLive } from './viewer-live';
import { RecoverDialog } from '../files/recover-dialog';
import { assertReplaceable } from '../files/content-replacement';
import { wireTellMe } from './viewer-tell-me';
import { createPanZoom, ViewerPanZoom } from './viewer-pan-zoom';
import {
	createOptionsDialog,
	readStatusBarTheme,
	ViewerProfile,
	type StatusBarTheme,
} from './viewer-options';
import { ViewerShare } from './viewer-share';
import { attachVisioShare, type VisioShareUi } from './viewer-share-ui';
import type { VisioCollaborationOptions, VisioCollaborationState } from './collaboration-types';
import { wireStencil } from './viewer-stencil';
import { createRulers, type Rulers } from './viewer-ruler';
import {
	TYPED_FORMAT_MESSAGE,
	TYPED_FORMAT_REFUSED,
	type ViewerInlineText,
} from './viewer-inline-text';
import { PASTED_PLAIN } from './inline-text-clipboard';
import { TYPED_TEXT_KEPT } from './kept-text';
import { isEditTooLarge } from './edit-shape-limit';
import { createCanvasEditing } from './canvas-editing';
import { ViewerChrome, viewerChromeTemplate } from './viewer-chrome';
import { ViewerCanvas } from './viewer-canvas';
import { lookOutsidePaper } from './outside-paper';
import { ViewerCommands } from './viewer-commands';
import { ViewerPresentation } from './viewer-presentation';
import type { ViewerLineEndpoints } from './viewer-line-endpoints';
import type { ViewerControlHandles } from './viewer-control-handles';
import type { ViewerRotationHandle } from './viewer-rotation-handle';
import type { ViewerResizeHandles } from './viewer-resize-handles';
import {
	EDIT_TOOK_TOO_LONG,
	FORMATTING_COMPUTED,
	MODULE_LOAD_MESSAGE,
	PROTECTED_BACKGROUNDS,
	PROTECTED_MASTERS,
	editErrorMessage,
	editSizeLimit,
} from 'ooxml-core/visio/ui';
import { registerViewerControls } from './office-ui';
import { hasPlainPictures, loadPicturePainter } from './picture-filter';
import { exportPageSvg, type SvgExportOptions, type SvgExportResult } from './export-svg';
import { pdfOptionsFor } from './viewer-pdf-options';
import type { PdfFontFile } from 'ooxml-core/pdf/write';
import { applyHostRibbonTabs } from '../embedding/host-ribbon-tabs';
import { ProductVba } from '../vba/product';
import { macrosIdle, writeBetweenMacros } from '../vba/session/turns';
import {
	createPrintSnapshot,
	type CurrentPagePrintSnapshotOptions,
	type PrintSnapshot,
} from './print-snapshot';

/** Announcements the dictionaries translate as they are; the others are in English. */
const TRANSLATED_MESSAGES: ReadonlySet<string> = new Set([
	MODULE_LOAD_MESSAGE,
	TYPED_FORMAT_MESSAGE,
	TYPED_FORMAT_REFUSED,
	PASTED_PLAIN,
	FORMATTING_COMPUTED,
	EDIT_TOOK_TOO_LONG,
	PROTECTED_SHAPE_MESSAGE,
	PROTECTED_BACKGROUNDS,
	PROTECTED_MASTERS,
]);
const BaseElement = (
	typeof HTMLElement === 'undefined' ? class {} : HTMLElement
) as typeof HTMLElement;

export class VisioViewerElement extends BaseElement {
	readonly #vba: ProductVba;
	#vbaDirty = false;
	#signedSource = false;
	#recoveredCopy = false;
	#vbaRevision = 0;
	/** False while the drawing cannot be edited: `canEdit`, `readOnly`, a `viewer` role or `capabilities.edit`. */
	get canEdit(): boolean {
		return this.controller.canEdit;
	}
	set canEdit(value: boolean) {
		this.controller.canEdit = value;
	}
	/**
	 * The host customisation (`VisioCustomization`): `capabilities`, `ribbon.hiddenTabs`,
	 * `backstage.extraPages` and `contextMenu.extraCommands`. Applied when the object identity changes; null restores the
	 * defaults.
	 */
	get customization(): VisioCustomization | null {
		return this.#custom.input;
	}
	set customization(value: VisioCustomization | null | undefined) {
		this.#assertAlive();
		if (!this.#custom.set(value ?? null)) return;
		this.controller.setCapabilityReadOnly(!this.#custom.resolved.canEdit);
		applyVisioCommandVisibility(this.#root, this.#custom.resolved);
		applyHostRibbonTabs(this.#toolbar, this.#custom.resolved.hiddenTabs);
		this.#applyTabs();
		this.#signatures.setActivatable(!this.#custom.resolved.fileHidden);
		this.#backstage.refreshCustomization();
		this.#renderTitle();
		// Commands that need a host service follow it.
		this.#commands.render(this.controller.state);
	}
	readonly #custom = new ViewerCustomizationState();
	/** The progress text of a save to host storage, shown in the title bar while it runs. */
	#saveLabel: string | undefined;
	/**
	 * The inverse of `canEdit`: true makes the drawing read-only and wins over `canEdit`. A
	 * collaboration `viewer` role also reads as read-only, and turning this off never lifts it.
	 */
	get readOnly(): boolean {
		return this.controller.readOnly;
	}
	set readOnly(value: boolean) {
		this.controller.readOnly = value;
	}
	/**
	 * Shares the open drawing in a room (the shared embedding contract of `ooxml-core/collab`):
	 * while set, the drawing is shared and one loaded later rejoins; null leaves the room.
	 */
	get collaboration(): VisioCollaborationOptions | null {
		return this.#share.wanted;
	}
	set collaboration(value: VisioCollaborationOptions | null | undefined) {
		this.#share.want(value ?? null);
	}
	/**
	 * Host-owned storage (`ooxml-core/embedding`). When set, File > Save and the Quick Access Save
	 * hand the drawing to `storage.save()` and mark it saved instead of downloading a copy, File >
	 * Open asks `storage.open()` when it has one, and AutoRecover keeps its copies through the
	 * storage's recovery methods (when it has all three) instead of IndexedDB. The cancelable
	 * `file-command` event still fires first.
	 */
	get storage(): DocumentStorage | null {
		return this.#storage ?? null;
	}
	set storage(value: DocumentStorage | null | undefined) {
		// What it had before stays the storage of the open drawing.
		if (this.#file) this.#file.storage ??= this.#storage;
		this.#storage = value ?? undefined;
		this.#live.sync();
	}
	/**
	 * AutoSave: whether the changes others store are shown while the drawing is open, and its own are
	 * saved by themselves. Does what the switch in the title bar does, for a drawing whose storage
	 * offers it (`storage.live`), and is remembered while that still loads. The next drawing starts
	 * with it on. `live-status` tells how it goes.
	 */
	setLiveEnabled(isEnabled: boolean): void {
		this.#assertAlive();
		this.#live.setEnabled(isEnabled);
	}
	/**
	 * Cloud places for File > Open (`ooxml-core/embedding` `CloudFileProvider`, for example
	 * OneDrive). When non-empty, Open shows This device and one place per provider that lists
	 * `.vsdx` drawings. A drawing opened there loads like any other, is read-only when the file
	 * is (or the host already made the viewer read-only), and saves through its own storage until
	 * another drawing loads. An empty list restores the plain Open page.
	 */
	get fileProviders(): readonly CloudFileProvider[] {
		return this.#fileProviders;
	}
	set fileProviders(value: readonly CloudFileProvider[] | null | undefined) {
		this.#assertAlive();
		this.#fileProviders = [...(value ?? [])];
		this.#backstage.setFileProviders(this.#fileProviders);
	}
	/**
	 * Font files the host supplies, the `fonts` option every product takes: `{ family, data,
	 * bold?, italic? }` bytes, `{ family, src }` URLs the host serves, or ready `FontFace`s. They are
	 * added to this viewer's document before a loaded drawing's text is first measured and painted
	 * (a drawing given as a `document` model draws at once and redraws when they have loaded), the
	 * page is laid out again when the option changes, File > Print registers them in its print
	 * frame, and File > Export > PDF embeds the byte entries (and `data:`/`blob:` URL entries) as
	 * subsets. The faces are removed when the option changes and while the viewer is disconnected.
	 * Assigning the same files again (a new array of the same entries) changes nothing. Nothing is
	 * fetched except a URL the host names, and nothing is stored.
	 */
	get fonts(): HostFontsOption {
		return this.#hostFonts.option;
	}
	set fonts(value: HostFontsOption) {
		this.#hostFonts.option = value;
	}
	/**
	 * @deprecated Use `fonts`, which also draws and prints with the faces. TrueType fonts File >
	 * Export > PDF embeds (as subsets) so text outside the standard fonts' character set, or in a
	 * particular typeface, stays real text; `fonts` entries win over these for the same family and
	 * style. The host supplies the bytes (nothing is bundled); a font whose licence forbids
	 * embedding is reported and skipped.
	 */
	pdfFonts: readonly PdfFontFile[] = [];
	/**
	 * Webfont fallback for fonts the drawing uses that the reader has not installed (Calibri,
	 * Cambria, Aptos and other Office fonts load as their metric-compatible clones Carlito,
	 * Caladea and so on; other catalogue families load as themselves), so text wraps as saved.
	 * This is the host's decision: unset leaves it to the reader's File > Options > Trust Center
	 * toggle (off until the reader turns it on, then Google Fonts); a value set here shows that
	 * toggle read-only. `false`: off, no request is made. `{ baseUrl }`: CSS2 requests go to that
	 * mirror (an absolute http(s) URL without credentials, query or fragment; anything else warns
	 * and stays off), for example `{ baseUrl: 'https://fonts.googleapis.com/css2' }` for Google
	 * itself. Only public catalogue family names are sent, never text. Read when a drawing loads:
	 * the first show waits briefly (150 ms, with the loading state up) for the faces, and a face that
	 * arrives later redraws the page. Setting it applies to the open drawing at once.
	 */
	get googleFonts(): GoogleFontsOption | undefined {
		return this.#webfonts.option;
	}
	set googleFonts(value: GoogleFontsOption | undefined) {
		this.#webfonts.option = value;
		this.#syncTrust();
		void this.#refreshWebfonts();
	}
	/** What `collaboration-change` last reported. */
	get collaborationState(): VisioCollaborationState {
		return this.#share.state;
	}
	/** Leaves the room and clears `collaboration`. A host-owned session stays alive. */
	stopCollaboration(): void {
		this.#share.stop();
	}
	/** Restarts the connection, keeping the shared drawing and queued offline changes. */
	reconnectCollaboration(): void {
		this.#share.reconnect();
	}
	static observedAttributes = ['lang', 'locale', 'theme'];
	readonly #theme = new ViewerTheme(this);
	/**
	 * `light` or `dark` scope the shared Office theme to this viewer (its own `data-office-theme`);
	 * `auto`, the default, inherits the page's. Reflects the `theme` attribute.
	 */
	get theme(): VisioThemeMode {
		return this.#theme.mode;
	}
	set theme(value: VisioThemeMode | null | undefined) {
		this.#theme.mode = value;
	}
	/** `--vv-*` colour overrides applied inline (`{ accent: '#0f6cbd' }`); null removes them. */
	get themeColors(): VisioThemeColors | null {
		return this.#theme.colors;
	}
	set themeColors(value: VisioThemeColors | null | undefined) {
		this.#theme.colors = value;
	}
	#overflow: { refit(): void } | undefined;
	// Edits measure text (TEXTWIDTH) with the host's `fonts` too: the request carries them.
	readonly controller = new ViewerController(
		createWorkerParser(),
		undefined,
		createWorkerEditor(undefined, undefined, () => this.#hostFonts.option),
	);
	#root: ShadowRoot;
	#disposeInputs: () => void;
	#viewport: HTMLDivElement;
	#zoomSlider: HTMLElement & { value: number; disabled: boolean };
	#announcement: string | undefined;
	/** The refused edit whose announcement says more than its error: that typed text is kept. */
	#keptFor: unknown;
	#commands: ViewerCommands;
	#presentation: ViewerPresentation;
	#lineEndpoints: ViewerLineEndpoints;
	#controlHandles: ViewerControlHandles;
	#rotationHandle: ViewerRotationHandle;
	#resizeHandles: ViewerResizeHandles;
	#handleState: ViewerState | undefined;
	#rulers: Rulers;
	#canvas: ViewerCanvas;
	#panZoom: ViewerPanZoom;
	#profile: ViewerProfile;
	#share: ViewerShare;
	#shareUi: VisioShareUi;
	#backstage: ViewerBackstage;
	#live: ViewerLive;
	#liveNotice: HTMLElement | undefined;
	/** The load of a stored drawing, whose storage is only set once it is open. */
	#opening: number | undefined;
	/**
	 * The file of the open drawing; a new drawing, or one of this device, has none yet. `storage` is
	 * the host's storage it is in, unknown until the host has set one. Another storage is that of the
	 * drawing the host loads next: the open one is only stored there when the user saves it.
	 */
	#file: { storage: DocumentStorage | undefined } | undefined;
	/** The file of the open drawing while another drawing loads, which may yet fail. */
	#left:
		| {
				storage: DocumentStorage | undefined;
				file: { storage: DocumentStorage | undefined } | undefined;
				followed: DocumentStorage | undefined;
				readOnly: boolean;
		  }
		| undefined;
	#pointer: ViewerPointerGestures;
	#sizePosition: ViewerSizePosition;
	#inlineSize: ViewerInlineSize;
	#fileName = '';
	/**
	 * File > New started this drawing and it has not been stored yet: its first save is a Save As, so
	 * a host never writes it over the file that was open before. (Before 3.0 it was a plain save.)
	 */
	get #startedNew(): boolean {
		const { sourceGeneration: source } = this.controller;
		return source === this.#newSource || (!!this.#creating && source !== this.#creating.from);
	}
	/** The source (`sourceGeneration`) that File > New made; any other drawing has another one. */
	#newSource: number | undefined;
	/** A File > New that runs: what it shows is new from the moment the host hears of it. */
	#creating: { from: number } | undefined;
	/** A downloaded copy is about to mark the drawing saved; it does not give it a file. */
	#downloading = false;
	#storage: DocumentStorage | undefined;
	#fileProviders: readonly CloudFileProvider[] = [];
	/** The storage of the drawing opened from a cloud place; it wins over `storage` until another loads. */
	#openedStorage: DocumentStorage | undefined;
	#loadToken = 0;
	#findBar: FindBar;
	/** The signature badge (status bar) and load notice (under the ribbon); both open File > Info. */
	#signatures: SignatureChrome;
	#replace: ViewerReplace;
	#status: HTMLSpanElement;
	#omitted: HTMLElement;
	/** Under the ribbon: what sharing left out of the drawing shown. */
	readonly #shareNotices = document.createElement('div');
	#titleBar: HTMLElement;
	#toolbar: HTMLDivElement;
	#ribbonAddIns: readonly RibbonAddInTab[] = [];
	#chrome: ViewerChrome;
	#edit: ViewerInlineText;
	#notes: HTMLUListElement;
	#unsubscribe: () => void;
	#eventUnsubscribe: () => void;
	/** While connected: charts and 3-D shapes drawn before their painters loaded, drawn again. */
	#stopChartPainter: (() => void) | undefined;
	#chartPainterLoaded = () => {
		if (this.#disposed || !this.#viewport.querySelector(PENDING_PAINT)) return;
		this.#canvas.invalidate();
		this.#render(this.controller.state);
	};
	#disposed = false;
	#behaviour: VisioBehaviour = DEFAULT_BEHAVIOUR;
	#mini: ViewerMiniToolbar;
	#livePreview: ViewerLivePreview;
	#recover: ViewerAutoRecover;
	/** A drawing shown in place of the real one while a gallery tile is previewed. */
	#preview: { document: VisioDocument; base: VisioDocument | null } | undefined;
	#suspended = false;
	#accessibility: AccessibilityFollower | undefined;
	#stopFontEvents: (() => void) | undefined;
	#webfonts = new ViewerWebfonts(() => this.ownerDocument);
	/** The host's `fonts`; a change that has loaded measures and paints text again. */
	#hostFonts = new ViewerHostFonts(
		() => this.ownerDocument.fonts,
		() => this.#fontsChanged(),
	);
	#fontsChanged = () => {
		if (this.#disposed) return;
		this.#canvas.invalidate();
		this.#render(this.controller.state);
	};
	constructor() {
		super();
		this.#root = this.attachShadow({ mode: 'open' });
		// Shared Office controls must be defined before the static template upgrades them.
		registerViewerControls();
		installOfficeUiThemeFor(this);
		// This template is static, never document content.
		this.#root.innerHTML = `<style>${visioThemeAliases}${viewerStyles}${canvasAndRibbonStyles}${accessibilityModes}</style>${viewerChromeTemplate}`;
		const workspace = this.#root.querySelector('.workspace')!;
		this.#findBar = createFindBar(document);
		const ribbon = createRibbon(document);
		applyKeyTips(ribbon);
		this.#titleBar = createTitleBar(document);
		this.#signatures = createSignatureChrome(document, () => this.#backstage.show('info'));
		const vbaNotices = document.createElement('div');
		workspace.before(
			this.#titleBar,
			ribbon,
			this.#findBar,
			this.#signatures.notice,
			this.#shareNotices,
			vbaNotices,
		);
		this.#vba = new ProductVba(this, () =>
			this.controller.state.edit.sourceAvailable
				? {
						product: 'visio',
						appName: 'Microsoft Visio',
						dialogs: this.#root,
						notices: vbaNotices,
						fileName: () => this.#fileName,
						locale: () => this.#locale(),
						readOnly: () => !this.canEdit || !!this.collaboration,
						activeContent: () => this.#custom.input?.activeContent,
						officeHost: async (signal) =>
							(await import('./vba-host')).drawingVbaHost(
								this.controller,
								() => this.#fileName,
								() => this.#vba.enabled && !this.collaboration,
								signal,
							),
						onChange: () => {
							this.#vbaRevision++;
							this.#vbaDirty = true;
							this.#live.drawing?.edited();
							this.dispatchEvent(
								new CustomEvent('document-change', {
									detail: { document: this.document, dirty: true, kind: 'vba' },
									bubbles: true,
									composed: true,
								}),
							);
						},
						onNotice: (message) => {
							this.#announce(message);
						},
					}
				: null,
		);
		workspace.prepend(createShapesStrip(document), createShapesWindow(document));
		workspace.append(createPanZoom(document), createSizePosition(document));
		this.#root.append(
			createBackstage(document),
			createOptionsDialog(document),
			...createContextMenus(document),
		);
		workspace.after(createPageTabs(document), createStatusBar(document));
		this.#root.querySelector('[data-language-status]')!.after(this.#signatures.badge);
		this.#viewport = this.#root.querySelector('.viewport')!;
		lookOutsidePaper(this.#root, this.#viewport);
		this.#rulers = createRulers(this.#viewport);
		this.#zoomSlider = this.#root.querySelector('office-ui-zoom-slider')!;
		this.#status = this.#root.querySelector('[data-status]')!;
		this.#omitted = this.#root.querySelector('.status-omitted')!;
		this.#toolbar = this.#root.querySelector('.toolbar')!;
		const say = (message: string): void => {
			this.#announce(message);
		};
		const recoverDialog = new RecoverDialog(this.#root, say, () => this.#locale());
		const browserStore = indexedDbRecoveryStore();
		this.#recover = new ViewerAutoRecover(
			this.controller,
			() => this.#fileName,
			() => storageRecoveryStore(this.#storage) ?? browserStore,
			(offer) => recoverDialog.show(offer),
			undefined,
			undefined,
			async (bytes, requiresCopy) => {
				const source = this.controller.sourceGeneration;
				const revision = this.controller.documentGeneration;
				const project = this.#vbaRevision;
				const protect =
					this.#signedSource || this.requiresMacroCopy || !!this.document?.vba?.hasProject;
				await this.controller.restoreRecovery(
					bytes,
					() =>
						!this.#disposed &&
						!this.collaboration &&
						project === this.#vbaRevision &&
						!this.#vbaDirty &&
						!this.controller.state.edit.dirty,
				);
				if (
					this.#disposed ||
					source !== this.controller.sourceGeneration ||
					this.controller.documentGeneration !== revision + 1
				)
					return;
				this.#recoveredCopy = requiresCopy || protect || !!this.document?.vba?.hasProject;
				this.#loadProject(bytes);
			},
			{
				dirty: () => this.#vbaDirty,
				requiresCopy: () =>
					this.#recoveredCopy || this.requiresSignatureCopy || this.requiresMacroCopy,
				snapshot: (bytes) => this.#vba.save(bytes, true),
				macros: this.#vba,
			},
		);
		this.#mini = new ViewerMiniToolbar(this.#root, this.#toolbar);
		this.#livePreview = new ViewerLivePreview(
			this.#root,
			this.controller,
			(document) => {
				this.#preview = { document, base: this.controller.state.document };
				this.#render(this.controller.state);
			},
			() => {
				if (!this.#preview) return;
				this.#preview = undefined;
				this.#render(this.controller.state);
			},
		);
		const announce = (message: string): void => {
			this.#announce(message);
		};
		// The same gestures the standalone building-block canvas uses; here the ribbon owns the tool.
		const editing = createCanvasEditing(this.#viewport, this.controller, {
			pointerActive: () => this.#commands.tool === 'pointer',
			announce,
			snap: (page, ids, delta, axis) =>
				this.#commands.layoutCommands.guides.snap(page, ids, delta, this.#commands.gridStep, axis),
			clearSnap: () => this.#commands.layoutCommands.guides.clearHints(),
			resizeSnap: {
				settings: () => this.#commands.layoutCommands.guides.resizeSnapSettings(),
				hint: (page, lines, matches) =>
					this.#commands.layoutCommands.guides.resizeHints(page, lines, matches),
				clear: () => this.#commands.layoutCommands.guides.clearHints(),
			},
		});
		this.#edit = editing.edit;
		this.#pointer = editing.pointer;
		this.#lineEndpoints = editing.lineEndpoints;
		this.#controlHandles = editing.controls;
		this.#rotationHandle = editing.rotation;
		this.#resizeHandles = editing.resize;
		// Selecting text in the editor shows the Mini Toolbar over it; collapsing the selection hides it.
		let selected = '';
		this.#edit.onSelection = (at) => {
			if (at) this.#mini.showAt(at.x, at.y);
			else this.#mini.hide();
			const { start, end } = this.#edit.selection ?? { start: 0, end: 0 };
			const next = start === end ? '' : `${start}:${end}`;
			if (next === selected) return;
			selected = next;
			this.#commands.textSelectionChanged();
		};
		this.#edit.clipboard.blocked = (operation) =>
			visioActionBlocked(this.#custom.resolved, { type: 'clipboard', operation });
		this.#edit.onCaret = () => this.#commands.textSelectionChanged();
		this.#edit.onThesaurus = () =>
			this.#commands.run({ type: 'text-feature', feature: 'thesaurus' });
		this.#edit.onFormat = (property) => this.#commands.run({ type: 'text-toggle', property });
		this.#notes = this.#root.querySelector('.backstage-notes ul')!;
		this.#canvas = new ViewerCanvas(
			this.#viewport,
			this.#notes,
			this.#root.querySelector('.backstage-notes')!,
			this.#root.querySelector('.shape-inspector')!,
			(from, to) =>
				translateRibbonText(normalizeVisioLocale(this.#locale()), 'Connects {from} to {to}')
					.replace('{from}', from)
					.replace('{to}', to),
		);
		this.#chrome = new ViewerChrome(this.#root, this.controller);
		const zoom = this.#pointer.zoom;
		this.#panZoom = new ViewerPanZoom(this.#root, this.#viewport, this.controller, zoom, (open) =>
			this.#checkCommand('pan-zoom', open),
		);
		zoom.onPreview = (value) => {
			this.#zoomSlider.value = Math.round(value * 100);
			this.#panZoom.render();
			// The rotation handle sits over the drawing window, not on the scaled paper.
			this.#rotationHandle.render(this.controller.state);
		};
		this.#inlineSize = new ViewerInlineSize(this.#root, this.controller);
		this.#sizePosition = new ViewerSizePosition(this.#root, this.controller, (open) =>
			this.#checkCommand('size-position', open),
		);
		this.#replace = new ViewerReplace(this.#findBar, this.controller, (message) => {
			this.#announce(message);
		});
		this.#presentation = new ViewerPresentation(this.#root, this.controller);
		this.#commands = new ViewerCommands({
			locale: () => this.#locale(),
			inlineText: () => this.#edit,
			macros: () => void this.#vba.open('macros'),
			blocked: (action) => visioActionBlocked(this.#custom.resolved, action),
			commandHidden: (id) => this.#custom.resolved.commands.has(id),
			proofing: () => this.#custom.resolved.proofing,
			root: this.#root,
			viewport: this.#viewport,
			controller: this.controller,
			zoom,
			toolChanged: () => {
				this.#pointer.render(this.controller.state);
				this.#lineEndpoints.render(this.controller.state);
				this.#controlHandles.render(this.controller.state);
				this.#rotationHandle.render(this.controller.state);
				this.#resizeHandles.render(this.controller.state);
			},
			fit: (mode) => this.#fit(mode),
			togglePane: (pane) => this.#chrome.togglePane(pane),
			reveal: (panel) => this.#reveal(panel),
			rulers: this.#rulers,
			togglePanZoom: () => this.#panZoom.toggle(),
			present: () => this.#presentation.start(),
			presenting: () => this.#presentation.active,
			toggleSizePosition: () => this.#sizePosition.toggle(),
			focusSearch: () => {
				this.#chrome.closeRibbonPopups();
				this.#replace.showFind();
			},
			focusReplace: () => {
				this.#chrome.closeRibbonPopups();
				this.#replace.showReplace();
			},
			announce: (message) => {
				this.#announce(message);
			},
		});
		const profileChanged = (): void => this.#renderTitle();
		this.#profile = new ViewerProfile(
			this.#root,
			profileChanged,
			{
				get: () => (this.#dark() ? 'dark' : this.statusBar),
				set: (theme) => {
					if (theme !== 'dark') this.statusBar = theme;
					if ((theme === 'dark') !== this.#dark())
						this.#requestScheme(theme === 'dark' ? 'dark' : 'light');
				},
			},
			(behaviour) => {
				this.#behaviour = behaviour;
				this.#applyBehaviour();
			},
			{ ribbon: this.#toolbar, locale: () => this.#locale() },
		);
		this.#share = new ViewerShare(this.#root, this.controller, () => this.#profile.profile);
		this.#share.onChange = (detail) => {
			this.#live.sync();
			this.#shareUi?.refresh();
			this.dispatchEvent(
				new CustomEvent('collaboration-change', { detail, bubbles: true, composed: true }),
			);
		};
		this.#shareUi = attachVisioShare({
			element: this,
			root: this.#root,
			ribbon: this.#toolbar,
			share: this.#share,
			profile: () => this.#profile.profile,
			locale: () => this.#locale(),
		});
		this.#share.locale = () => this.#locale();
		this.#share.onLeftOut = (message) =>
			showNoticeBar(
				this.#shareNotices,
				message,
				translateRibbonText(normalizeVisioLocale(this.#locale()), 'Close'),
			);
		this.#share.onError = (error) =>
			this.dispatchEvent(
				new CustomEvent('document-error', { detail: error, bubbles: true, composed: true }),
			);
		this.#backstage = new ViewerBackstage({
			root: this.#root,
			fileName: () => this.#fileName,
			locale: () => this.#locale(),
			load: async (source, isStored) => {
				await this.#load(source, undefined, isStored);
			},
			startNew: async (template) => {
				// First: an open room would take the new drawing, and peers save it over their file.
				this.#share.stop();
				const creating = { from: this.controller.sourceGeneration };
				this.#creating = creating;
				try {
					if (template && template !== 'blank') await this.createFromTemplate(template);
					else await this.createBlankDrawing();
				} finally {
					// Unless a file opened meanwhile, or the host has stored the new drawing already.
					if (this.#creating === creating && !this.#disposed) {
						if (this.#startedNew) this.#newSource = this.controller.sourceGeneration;
						this.#creating = undefined;
					}
				}
			},
			startedNew: () => this.#startedNew,
			exportVsdx: () => this.#saveDrawing(),
			macrosIdle: () => macrosIdle(this.#vba),
			exportLegacyCopy: (edits) => this.controller.exportLegacyCopy(edits),
			// Downloaded as it is now, the drawing is saved, unless an edit is still being applied.
			// It still has no file in the host's storage, so `#startedNew` stays.
			downloaded: () => {
				const { edit, loading } = this.controller.state;
				if (edit.busy || loading) return;
				this.#downloading = true;
				try {
					this.markClean();
					giveFeedback('done');
				} finally {
					this.#downloading = false;
				}
			},
			exportSvg: async () => {
				const { document: model, pageIndex } = this.controller.state;
				const result = this.exportSvg();
				if (!hasPlainPictures(result.svg)) return result;
				const painter = await loadPicturePainter().catch(() => undefined);
				return painter?.exportPaintedSvg(model!, pageIndex) ?? result;
			},
			printPage: () => {
				const { document: model, pageIndex } = this.controller.state;
				if (!model) return undefined;
				const output = visioOutputDocument(model, [pageIndex], 'print');
				return renderPage(output, output.pages[pageIndex]!, { interactive: false });
			},
			exportPicture: async (format, choice) => {
				const { document: model, pageIndex } = this.controller.state;
				if (!model) throw new Error('Open a drawing before exporting.');
				const doc = this.ownerDocument;
				// What writes a file loads on first use, so opening a drawing never downloads it.
				if (format === 'png') {
					const { exportPagePng } = await import('./viewer-export');
					let plain = false;
					const blob = await exportPagePng(doc, model, pageIndex, () => (plain = true));
					return { blob, pageIndex, plain };
				}
				const { exportDocumentPdfDetailed } = await import('./viewer-pdf');
				const result = await exportDocumentPdfDetailed(doc, model, {
					...pdfOptionsFor(choice ?? { scope: 'all' }, pageIndex),
					fonts: await this.#hostFonts.pdfFonts(this.pdfFonts),
				});
				return { blob: result.blob, pageIndex, report: result };
			},
			closeDocument: () => {
				this.#fileName = '';
				this.#recoveredCopy = false;
				this.#signedSource = false;
				this.#vbaDirty = false;
				this.#vba.document();
				this.#forgetOpenedFile();
				this.controller.setDocument(null);
			},
			showOptions: () => this.#profile.showOptions(),
			announce: (message) => {
				if (message !== undefined) return this.#announce(message);
				this.#announcement = undefined;
				this.#render(this.controller.state);
			},
			noteCount: () => this.#notes.children.length,
			pageSetup: () =>
				this.#commands.run({ type: 'page-setup', command: { op: 'dialog', tab: 'print' } }),
			fileCommand: (command) => announceFileCommand(this, command),
			storage: () => this.#openedStorage ?? this.#storage,
			openCloudFile: (file) => this.openCloudFile(file),
			sourceGeneration: () => this.controller.sourceGeneration,
			revision: () => this.#saveRevision(),
			dirty: () => this.controller.state.edit.dirty || this.#vbaDirty,
			commitText: () =>
				this.#edit.editing || this.controller.state.edit.busy
					? this.controller.commitTextEdit().then(({ status }) => status !== 'refused')
					: undefined,
			savedToStorage: (name, revision, storage) => {
				const isSameFile = this.#fileName === name;
				if (storage !== this.#openedStorage) this.#file = { storage };
				this.#savedToStorage(name, revision);
				if (isSameFile) this.#live.drawing?.saved();
				else this.#live.restart();
			},
			showStored: (version) =>
				this.#live.drawing?.showStored(version) ?? this.#replaceContent(version.bytes, true),
			merger: () => this.#live.drawing?.merge,
			reopen: async ({ bytes, fileName }) => {
				assertReplaceable({ open: this.isConnected, shared: !!this.collaboration });
				const storage = this.#openedStorage;
				if (storage) return this.#openStored({ bytes, fileName, storage, canEdit: true });
				await this.load(bytes, fileName);
			},
			noticeAfter: () => this.#shareNotices,
			saveProgress: (label, announce) => {
				if (this.#disposed) return;
				this.#saveLabel = label;
				if (label !== undefined && announce) {
					this.#announcement = label;
					this.#status.textContent = label;
				}
				this.#render(this.controller.state);
			},
			fileFailed: (error) =>
				this.dispatchEvent(
					new CustomEvent('document-error', {
						detail: error,
						bubbles: true,
						composed: true,
						cancelable: true,
					}),
				),
			customization: () => this.#custom.resolved,
			fonts: () => this.#hostFonts.option,
			regionContext: (region) => ({
				region,
				viewer: this,
				locale: this.#locale(),
				canEdit: this.controller.canEdit,
				pageIndex: this.controller.state.pageIndex,
				pageCount: this.controller.state.document?.pages.length ?? 0,
				close: () => this.#backstage.hide(),
			}),
		});
		this.#live = new ViewerLive({
			controller: this.controller,
			root: this.#root,
			storage: () => this.#openedStorage ?? this.#storage,
			hasFile: () =>
				this.isConnected &&
				!this.#suspended &&
				this.#opening === undefined &&
				this.#isInStorage() &&
				!this.collaboration &&
				!this.#share.active,
			locale: () => this.#locale(),
			revision: () => this.#saveRevision(),
			isDirty: () => this.controller.state.edit.dirty || this.#vbaDirty,
			// Pending macro edits belong to the project that is open: they wait for File > Save.
			isBusy: () => {
				const { loading, edit } = this.controller.state;
				const isEditing = this.#edit.editing || this.#replace.pending || this.#vbaDirty;
				const isWriting = edit.busy || this.#vba.busy || this.#backstage.saving;
				return loading || isEditing || this.presenting || isWriting;
			},
			canSave: () =>
				this.canEdit &&
				!this.#custom.resolved.commands.has('download') &&
				!this.requiresSignatureCopy &&
				!this.requiresMacroCopy &&
				!this.requiresRecoveryCopy &&
				documentSaveReason(this.#fileName, storageFileName(this.#fileName)) === 'save',
			exportDrawing: () => this.#saveDrawing(),
			saveMeta: (bytes, keepOriginal) => drawingSaveMeta(bytes, this.#fileName, { keepOriginal }),
			stored: (name, revision) => this.#savedToStorage(name, revision),
			shown: ({ bytes, fileName }, project) => {
				if (this.#disposed) return;
				if (project) this.#loadProject(bytes);
				else this.#signedSource = !!this.document?.signatures;
				if (fileName) this.#fileName = fileName;
				if (!this.controller.state.edit.dirty) this.#recover.saved();
				this.#render(this.controller.state);
			},
			announce: (message) => this.#announce(message),
			notice: (message) => {
				this.#liveNotice?.remove();
				if (message === undefined) return;
				this.#liveNotice = this.ownerDocument.createElement('div');
				this.#shareNotices.after(this.#liveNotice);
				const close = translateRibbonText(normalizeVisioLocale(this.#locale()), 'Close');
				showNoticeBar(this.#liveNotice, message, close);
			},
			createParser: createWorkerParser,
			changed: (detail) => {
				this.#renderTitle();
				this.dispatchEvent(
					new CustomEvent('live-status', { detail, bubbles: true, composed: true }),
				);
			},
			stopped: () => this.#renderTitle(),
		});
		this.#disposeInputs = this.#wireInputs();
		// The first show of a loaded drawing waits (bounded) for its webfonts, so text is laid out
		// once with the real metrics instead of swapping from a stand-in face.
		this.controller.setBeforeParse((bytes) => this.#webfonts.prefetch(bytes));
		// The host's own fonts are registered before then as well (bounded the same way).
		this.controller.setBeforeShow((document) => {
			const host = this.#hostFonts.beforeShow();
			const web = this.#webfonts.base() === null ? undefined : this.#webfonts.load(document);
			return host && web ? Promise.all([host, web]) : (host ?? web);
		});
		this.#unsubscribe = this.controller.subscribe((state) => this.#render(state));
		this.#toolbar.addEventListener(RIBBON_PANELS_BUILT, (event) =>
			this.#ribbonPanelsBuilt((event as RibbonPanelsBuiltEvent).detail.panels),
		);
		this.#toolbar.addEventListener(RIBBON_MENUS_BUILT, (event) =>
			this.#ribbonMenusBuilt((event as RibbonMenusBuiltEvent).detail.menus),
		);
		// A host may acknowledge its save on `viewer.controller`.
		this.controller.onMarkClean = () => {
			// Only the call for the copy itself: a host that hears of it may store the drawing at once.
			if (this.#downloading) this.#downloading = false;
			else this.#stored();
		};
		this.#eventUnsubscribe = this.controller.onEvent((name, detail) => {
			this.dispatchEvent(new CustomEvent(name, { detail, bubbles: true, composed: true }));
		});
	}
	get document(): VisioDocument | null {
		return this.controller.state.document;
	}
	set document(value: VisioDocument | null) {
		++this.#loadToken;
		this.#fileName = '';
		this.#recoveredCopy = false;
		this.#signedSource = false;
		this.#vbaDirty = false;
		this.#vba.document();
		this.#forgetOpenedFile();
		this.controller.setDocument(value);
		void this.#refreshWebfonts();
	}
	get pageIndex(): number {
		return this.controller.state.pageIndex;
	}
	set pageIndex(value: number) {
		this.controller.setPage(value);
	}
	get zoom(): number {
		return this.controller.state.zoom;
	}
	set zoom(value: number) {
		this.controller.setZoom(value);
	}
	/**
	 * The status bar's look: `'neutral'` (the suite's bar, the default) or `'colorful'` (Visio's
	 * product colour). Reflects the `status-bar` attribute; `--vv-status-background` and
	 * `--vv-status-ink` recolour either.
	 */
	/**
	 * The interface language (the `locale` attribute). Empty when the host has not chosen one: the
	 * ribbon then follows File > Options, `lang`, the page and the browser, in that order.
	 */
	get locale(): string {
		return this.getAttribute('locale') ?? '';
	}
	set locale(value: string | null | undefined) {
		if (value) this.setAttribute('locale', value);
		else this.removeAttribute('locale');
	}
	get statusBar(): StatusBarTheme {
		return this.getAttribute('status-bar') === 'colorful' ? 'colorful' : 'neutral';
	}
	set statusBar(value: StatusBarTheme) {
		this.setAttribute('status-bar', value === 'colorful' ? 'colorful' : 'neutral');
	}
	/** Whether the page the viewer sits in is using the dark theme. */
	#dark(): boolean {
		return inDarkOfficeTheme(this);
	}
	/**
	 * Light or dark belongs to the page, which every editor on it shares. Ask the host with a
	 * cancelable `office-theme-request` (`{ scheme }`); when no host takes it, set the shared
	 * theme's `data-office-theme` on the document.
	 */
	#requestScheme(scheme: 'light' | 'dark'): void {
		const event = new CustomEvent('office-theme-request', {
			detail: { scheme },
			bubbles: true,
			composed: true,
			cancelable: true,
		});
		if (this.dispatchEvent(event)) this.ownerDocument.documentElement.dataset.officeTheme = scheme;
	}
	/**
	 * Tabs a host adds after Help, as an Office add-in does (Visio's ACROBAT tab). Each command
	 * runs its `run` callback and dispatches `office-ribbon-add-in` (`{ tab, command }`) from the
	 * viewer. Assign a new array to change them; a tab cannot take a built-in tab's id.
	 */
	get ribbonAddIns(): readonly RibbonAddInTab[] {
		return this.#ribbonAddIns;
	}
	set ribbonAddIns(value: readonly RibbonAddInTab[]) {
		this.#assertAlive();
		this.#ribbonAddIns = [...(value ?? [])];
		syncRibbonAddIns(this.#toolbar, this.#ribbonAddIns, {
			panelClass: 'ribbon-content',
			wrap: (doc, tab, groups) => [commandRow(doc, `${tab.label} commands`, groups)],
		});
	}
	get showToolbar(): boolean {
		return !this.#toolbar.hidden;
	}
	set showToolbar(value: boolean) {
		this.#assertAlive();
		this.#toolbar.hidden = !value;
		this.#titleBar.hidden = !value;
		// The status bar zoom stays: Simple view hides the ribbon, not the way to zoom.
	}
	get renderWarnings(): readonly string[] {
		return this.#canvas.warnings;
	}
	/** Package limits for subsequent drawing loads. Omitted fields use the core defaults. */
	get limits(): Partial<VisioPackageLimits> | undefined {
		return this.controller.limits;
	}
	set limits(value: Partial<VisioPackageLimits> | undefined) {
		this.controller.limits = value && { ...value };
	}
	/**
	 * Open a drawing. `fileName` names bytes or a blob in the title bar, as a File's own name does
	 * (a host such as the Office suite opens stored bytes); without either the drawing is Drawing1.
	 */
	async load(source: VsdxSource, fileName?: string): Promise<void> {
		await this.#load(source, fileName);
	}
	/** False when the drawing that was open stays. */
	async #load(source: VsdxSource, fileName?: string, isStored = true): Promise<boolean> {
		this.#assertAlive();
		const token = ++this.#loadToken;
		const generation = this.controller.sourceGeneration;
		this.#leaveFile();
		this.#creating = undefined;
		try {
			if (source instanceof Blob) {
				const limits = this.limits;
				await this.controller.loadSource(() => {
					assertLoadSize(source.size, limits);
					return source.arrayBuffer();
				});
			} else await this.controller.load(source);
		} catch (error) {
			if (token === this.#loadToken) this.#returnToFile();
			// A host shows the refusal as the viewer does: in the viewer's language.
			const message = error instanceof Error ? error.message : '';
			const shown = translateRibbonText(normalizeVisioLocale(this.#locale()), message);
			throw shown === message ? error : new Error(shown, { cause: error });
		}
		// A destroyed or superseded viewer keeps no name from a late load.
		if (this.#disposed || token !== this.#loadToken) return false;
		if (generation === this.controller.sourceGeneration) {
			// Cancelled, as when the viewer left the page: the name and file are those of what is open.
			this.#returnToFile();
			return false;
		}
		this.#left = undefined;
		this.#fileName =
			typeof File !== 'undefined' && source instanceof File ? source.name : (fileName ?? '');
		this.#recoveredCopy = false;
		this.#loadProject(source);
		// Said once it opens, not on the first refused edit: the drawing is read-only here.
		const tooLarge = editSizeLimit(this.controller.state.document);
		if (tooLarge)
			this.#announcement = translateRibbonText(
				normalizeVisioLocale(this.#locale()),
				`${tooLarge} It opens read-only.`,
			);
		this.#file = isStored ? { storage: this.#storage } : undefined;
		this.#render(this.controller.state);
		this.#live.sync();
		// Now the drawing has its name: offer back a copy kept from an earlier, unsaved session.
		this.#recover.opened();
		return true;
	}
	/**
	 * Shows `bytes`, an edited copy of the open drawing, as a change of it (see
	 * `ReplaceableContent`): the file keeps its name, storage and recovery data, the page, layer
	 * visibility and zoom stay, and the drawing is left dirty. It is one undo step, except in a
	 * drawing with macros, whose history starts afresh. A shared room merges it.
	 */
	async replaceContent(bytes: Uint8Array | ArrayBuffer): Promise<void> {
		return this.#replaceContent(bytes);
	}
	/** `stored`: the content is a stored version with edits of others, which Undo must not take out. */
	async #replaceContent(bytes: Uint8Array | ArrayBuffer, stored = false): Promise<void> {
		this.#assertAlive();
		const project = this.#vbaRevision;
		const check = () =>
			assertReplaceable({
				open: !this.#disposed && this.isConnected && !!this.document,
				readOnly: !this.canEdit,
				changed: this.#vbaRevision !== project || (stored && this.#edit.editing),
				shared: stored && !!this.collaboration,
			});
		check();
		const signed = this.#signedSource;
		const protect = this.requiresMacroCopy;
		const hadProject = !!this.document?.vba?.hasProject;
		const source = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
		const mayReplace = () => {
			check();
			// Before the change is announced: a host may save it at once.
			this.#recoveredCopy ||= protect;
			return true;
		};
		await this.controller.replaceSource(source, mayReplace, stored);
		if (this.#disposed) return;
		const vba = this.document?.vba;
		if (hadProject || vba?.hasProject || vba?.suspicious) this.#loadProject(source);
		this.#signedSource = signed;
		this.#recoveredCopy ||= hadProject && !vba?.hasProject;
		this.#render(this.controller.state);
	}
	/** The host stored what was exported at `revision`. */
	#savedToStorage(name: string, revision: unknown): void {
		const { edit, loading } = this.controller.state;
		// The host stored it: the drawing is saved, unless it was edited while the save ran.
		// Then it stays dirty and keeps its AutoRecover copy, which may hold the newer edits.
		if (this.#saveRevision() === revision && !edit.busy && !loading) this.markClean();
		giveFeedback('done');
		this.#stored();
		this.#fileName = name;
		this.#render(this.controller.state);
	}
	#renderTitle(state: ViewerState = this.controller.state): void {
		if (this.#disposed) return;
		renderTitleBar(
			this.#titleBar,
			state,
			this.#fileName,
			this.#profile.profile,
			quickAccessShown(this.#behaviour, this.#custom.resolved),
			this.#saveLabel,
			this.#live?.drawing?.title(state),
		);
	}
	#saveRevision(): string {
		return `${this.controller.documentGeneration}/${this.#vbaRevision}`;
	}
	#loadProject(source: VsdxSource): void {
		const vba = this.document?.vba;
		this.#signedSource = !!this.document?.signatures;
		this.#vbaDirty = false;
		this.#vba.document(
			vba?.hasProject || vba?.suspicious
				? {
						bytes: () => (source instanceof Blob ? source.arrayBuffer() : source),
						suspicious: vba.suspicious,
					}
				: undefined,
			true,
		);
	}
	/** Load the open drawing's webfonts, then redraw it once they arrived (relayout, same view). */
	async #refreshWebfonts(): Promise<void> {
		const readiness = await this.#webfonts.load(this.controller.state.document);
		if (!readiness || this.#disposed) return;
		this.#canvas.invalidate();
		this.#render(this.controller.state);
	}
	/** After an edit, load any newly picked font families and redraw once they arrive. */
	async #refreshWebfontsIfChanged(): Promise<void> {
		const readiness = await this.#webfonts.loadIfChanged(this.controller.state.document);
		if (!readiness || this.#disposed) return;
		this.#canvas.invalidate();
		this.#render(this.controller.state);
	}
	/**
	 * Another drawing is on its way. Until it is here, nothing of the open one may be stored: not in
	 * the new file, and its own is only its file again if the other does not open.
	 */
	#leaveFile(): void {
		const left = this.#left ?? {
			storage: this.#openedStorage,
			file: this.#file,
			followed: this.#live.followed,
			readOnly: this.controller.fileReadOnly,
		};
		this.#forgetOpenedFile();
		this.#left = left;
	}
	/** Whether the storage that saves go to is the one that has the file of the open drawing. */
	#isInStorage(): boolean {
		if (!this.#file) return false;
		const { storage } = this.#file;
		return !!this.#openedStorage || !storage || isSameLive(storage, this.#storage);
	}
	/** The other drawing did not open. */
	#returnToFile(): void {
		const left = this.#left;
		this.#left = undefined;
		if (!left || this.#disposed) return;
		this.#openedStorage = left.storage;
		const { file } = left;
		if (file && !left.storage) file.storage ??= left.followed;
		// A storage that was never followed may be that of the drawing that failed.
		if (left.storage || file?.storage || !this.#storage) this.#file = file;
		this.controller.setFileReadOnly(left.readOnly);
		this.#live.sync();
	}
	#forgetOpenedFile(): void {
		this.#left = undefined;
		this.#live.stop();
		this.#file = undefined;
		this.#openedStorage = undefined;
		clearNoticeBar(this.#shareNotices);
		clearSaveNotice(this.#shareNotices);
		this.controller.setFileReadOnly(false);
	}
	/**
	 * Opens a file a host got from a `CloudFileProvider` (its own picker or a start page), exactly as
	 * File > Open > OneDrive does: the drawing loads, is read-only when `file.canEdit` is false, and
	 * Save routes to `file.storage` until another drawing loads. Rejects when the load fails. Unlike
	 * File > Open it does not ask about unsaved changes: a host that wants that asks first.
	 */
	async openCloudFile(file: CloudOpenedFile): Promise<void> {
		return this.#openStored(file);
	}
	async #openStored(file: Omit<CloudOpenedFile, 'entry' | 'kind'>): Promise<void> {
		this.#assertAlive();
		const FileType = this.ownerDocument.defaultView?.File ?? File;
		const expected = this.#loadToken + 1;
		this.#opening = expected;
		let isOpen = false;
		try {
			isOpen = await this.#load(new FileType([new Uint8Array(file.bytes)], file.fileName));
		} finally {
			if (this.#opening === expected) this.#opening = undefined;
			// What was open stays, with its live changes.
			if (!isOpen) this.#live.sync();
		}
		// A destroyed viewer or a newer load owns the drawing now; this file is no longer open.
		if (!isOpen || this.#disposed || this.#loadToken !== expected) return;
		this.#openedStorage = file.storage;
		this.controller.setFileReadOnly(!file.canEdit);
		this.#live.sync();
		if (!file.canEdit) {
			const message = translateRibbonText(
				normalizeVisioLocale(this.#locale()),
				`Opened ${file.fileName} read-only.`,
			);
			this.#announce(message);
		}
	}
	/** Create a source-backed drawing and name only the accepted request. */
	async createBlankDrawing(options?: CreateVsdxOptions): Promise<void> {
		return this.#createDrawing(() => this.controller.createBlankDrawing(options));
	}
	/** Create a drawing from a File > New template (Blank Drawing, flowcharts, org chart). */
	async createFromTemplate(template: VisioTemplateId): Promise<void> {
		return this.#createDrawing(() => this.controller.createFromTemplate(template));
	}
	async #createDrawing(create: () => Promise<void>): Promise<void> {
		this.#assertAlive();
		const token = ++this.#loadToken;
		this.#leaveFile();
		const generation = this.controller.documentGeneration;
		const source = this.controller.sourceGeneration;
		try {
			await create();
		} finally {
			if (token === this.#loadToken && !this.#disposed) {
				if (source === this.controller.sourceGeneration) this.#returnToFile();
				// A save of the drawing that was open may have ended meanwhile.
				else this.#forgetOpenedFile();
			}
		}
		if (
			this.#disposed ||
			token !== this.#loadToken ||
			this.controller.documentGeneration !== generation + 1 ||
			this.controller.state.loading ||
			!this.controller.state.edit.sourceAvailable
		)
			return;
		this.#fileName = 'New drawing.vsdx';
		this.#recoveredCopy = false;
		this.#signedSource = false;
		this.#vbaDirty = false;
		this.#vba.document();
		this.#backstage.hide();
		this.#render(this.controller.state);
	}
	/** Leave Visio's File backstage and return to the drawing. */
	closeBackstage(): void {
		this.#assertAlive();
		this.#backstage.hide();
	}
	/** Open Visio's File backstage at a page (Info by default); nothing while File is hidden. */
	openBackstage(page?: BackstagePage): void {
		this.#assertAlive();
		this.#backstage.show(page);
	}
	/** Name of the last opened local file, or empty for bytes, models and closed drawings. */
	get fileName(): string {
		return this.#fileName;
	}
	applyEdits(edits: readonly VisioEdit[]): Promise<void> {
		this.#assertAlive();
		return this.controller.applyEdits(edits);
	}
	selectShapes(shapes: readonly VisioShapeSelection[]): void {
		this.#assertAlive();
		this.controller.selectShapes(shapes);
	}
	selectAll(): void {
		this.#assertAlive();
		this.controller.selectAll();
	}
	clearSelection(): void {
		this.#assertAlive();
		this.controller.clearSelection();
	}
	duplicateSelection(): Promise<void> {
		this.#assertAlive();
		return this.controller.duplicateSelection();
	}
	copySelection(): Promise<void> {
		this.#assertAlive();
		return this.#commands.clipboard('copy');
	}
	cutSelection(): Promise<void> {
		this.#assertAlive();
		return this.#commands.clipboard('cut');
	}
	pasteSelection(): Promise<void> {
		this.#assertAlive();
		return this.#commands.clipboard('paste');
	}
	replacePlainText(pageId: string, shapeId: string, text: string): Promise<void> {
		this.#assertAlive();
		return this.controller.replacePlainText(pageId, shapeId, text);
	}
	undo(): Promise<void> {
		this.#assertAlive();
		return this.controller.undo();
	}
	redo(): Promise<void> {
		this.#assertAlive();
		return this.controller.redo();
	}
	cancelEdit(): void {
		this.#assertAlive();
		this.controller.cancelEdit();
	}
	/** Visio's status bar: Page n of m, then the selection's Width, Height and Angle, and language. */
	#renderStatus(state: ViewerState): void {
		const set = (name: string, value: string) =>
			this.#root.querySelector(`[data-${name}-status]`)!.setAttribute('value', value);
		const shape = selectedShape(state.document, state.selectedShape, state.pageIndex);
		const inches = (value: number) => `${+value.toFixed(3)} in.`;
		const many = state.selectedShapes.length > 1;
		set(
			'width',
			many
				? `${state.selectedShapes.length} shapes selected`
				: shape
					? `Width: ${inches(shape.width)}`
					: '',
		);
		set('height', !many && shape ? `Height: ${inches(shape.height)}` : '');
		// Visio's Angle is counter-clockwise, in (-180°, 180°].
		const turn = shape?.rotation
			? ((((shape.rotation.angle * 180) / Math.PI) % 360) + 360) % 360
			: 0;
		const angle = turn > 180 ? turn - 360 : turn;
		set('angle', !many && shape ? `Angle: ${+angle.toFixed(2)}°` : '');
		set(
			'language',
			state.document
				? statusLanguage(this.lang || this.ownerDocument.documentElement.lang || navigator.language)
				: '',
		);
	}
	/** Shape text edits in place on the canvas; compatibility notes live in File > Info. */
	#reveal(panel: 'edit' | 'notes' | 'selection' | 'format'): void {
		if (panel === 'edit') this.#edit.start();
		else if (panel === 'notes') this.#backstage.show('info');
		else this.#chrome.reveal(panel);
	}
	/**
	 * The drawing at once. While a macro runs, which may have written only half of its changes, this
	 * throws: `saveDrawing()` waits for it.
	 */
	exportVsdx(): ReturnType<ViewerController['exportVsdx']> {
		this.#assertAlive();
		if (this.#vba.busy) throw new Error('Use saveDrawing() while a macro runs.');
		if (this.#vba.hasProjectChanges)
			throw new Error('Use saveDrawing() to include the pending VBA project edits.');
		const drawing = this.controller.exportVsdx();
		return this.#startedNew ||
			this.requiresSignatureCopy ||
			this.requiresMacroCopy ||
			this.requiresRecoveryCopy
			? { ...drawing, keepOriginal: true }
			: drawing;
	}

	/**
	 * Saves the drawing with any edits from the VBA editor, after a macro that runs. With
	 * `keepOriginal: true` the bytes must not replace the file that was opened: they leave something
	 * out, or File > New started a drawing without a file.
	 */
	async saveDrawing(): Promise<ReturnType<ViewerController['exportVsdx']>> {
		const startedNew = this.#startedNew;
		const drawing = await this.#saveDrawing();
		return startedNew ? { ...drawing, keepOriginal: true } : drawing;
	}
	#saveDrawing(): Promise<ReturnType<ViewerController['exportVsdx']>> {
		const source = this.controller.sourceGeneration;
		return writeBetweenMacros(
			this.#vba,
			() => this.#writeDrawing(),
			() => {
				if (source !== this.controller.sourceGeneration)
					throw new Error('The drawing or its VBA project changed while saving.');
			},
		);
	}
	async #writeDrawing(): Promise<ReturnType<ViewerController['exportVsdx']>> {
		this.#assertAlive();
		const revision = this.#saveRevision();
		const drawing = this.controller.exportVsdx();
		const keepOriginal =
			this.requiresSignatureCopy || this.requiresMacroCopy || this.requiresRecoveryCopy;
		const bytes = await this.#vba.save(drawing.bytes);
		this.#assertAlive();
		if (this.#saveRevision() !== revision)
			throw new Error('The drawing or its VBA project changed while saving.');
		return {
			...drawing,
			...(keepOriginal && { keepOriginal: true }),
			dirty: drawing.dirty || this.#vbaDirty,
			bytes,
		};
	}

	get macroSaveExtension(): string | undefined {
		return this.#vba.savedExtension;
	}

	get requiresSignatureCopy(): boolean {
		return (
			this.#vba.removesSignature ||
			(this.#signedSource && (this.#vbaDirty || this.controller.state.edit.dirty))
		);
	}

	get requiresMacroCopy(): boolean {
		return !!this.document?.vba?.suspicious;
	}

	get requiresRecoveryCopy(): boolean {
		return this.#recoveredCopy;
	}

	/**
	 * Acknowledge a save performed by the host. It is about the drawing shown now: after another one
	 * opened, or File > New, do not call it for a save that began before.
	 */
	markClean(): void {
		this.#vbaDirty = false;
		this.controller.markClean();
		this.#recover.saved();
	}
	/** The drawing has a file of its own now. */
	#stored(): void {
		this.#newSource = undefined;
		this.#creating = undefined;
		this.#file ??= { storage: this.#storage };
		this.#live.sync();
	}
	/** Start Visio's Presentation Mode on the current foreground page (F5). */
	startPresentation(): void {
		this.#assertAlive();
		this.#presentation.start();
	}
	/** Leave Presentation Mode; the drawing window's page, zoom and selection are unchanged. */
	exitPresentation(): void {
		this.#assertAlive();
		this.#presentation.exit();
	}
	get presenting(): boolean {
		return this.#presentation.active;
	}
	fit(): void {
		this.#assertAlive();
		this.#fit('page');
	}
	/** Visio Fit to Window shows the whole page; Page Width fills the canvas width. */
	#fit(mode: 'page' | 'width'): void {
		const page = this.document?.pages[this.pageIndex];
		if (page) this.zoom = fitZoom(this.#viewport, page, mode);
	}
	setLayerVisibility(pageId: string, layerId: string, visible: boolean | null): void {
		this.#assertAlive();
		this.controller.setLayerVisibility(pageId, layerId, visible);
	}
	resetLayerVisibility(pageId?: string): void {
		this.#assertAlive();
		this.controller.resetLayerVisibility(pageId);
	}
	/** Return a portable saved-display current-page snapshot without changing selection or downloading a file. */
	exportSvg(options?: SvgExportOptions): SvgExportResult {
		this.#assertAlive();
		const { document, pageIndex } = this.controller.state;
		if (!document) throw new Error('Open a document before exporting SVG.');
		return exportPageSvg(document, pageIndex, options);
	}
	/** Prepare only the captured current drawing, with what prints. No frame, download, print dialog or state change. */
	createPrintSnapshot(options?: CurrentPagePrintSnapshotOptions): PrintSnapshot {
		this.#assertAlive();
		if (
			options !== undefined &&
			(!options ||
				typeof options !== 'object' ||
				Array.isArray(options) ||
				'pageIndices' in options)
		)
			throw new Error('Current-page print snapshot options may only contain limits.');
		const { document, pageIndex } = this.controller.state;
		const generation = this.controller.documentGeneration;
		if (!document) throw new Error('Open a document before preparing a print snapshot.');
		const page = document.pages[pageIndex];
		const result = createPrintSnapshot(document, { ...options, pageIndices: [pageIndex] });
		this.#assertAlive();
		if (generation !== this.controller.documentGeneration || document.pages[pageIndex] !== page)
			throw new Error('The document changed while preparing the print snapshot.');
		return result;
	}
	destroy(): void {
		this.#vba.destroy();
		if (this.#disposed) return;
		this.#live.stop();
		this.#disposed = true;
		this.#accessibility?.detach();
		this.#share.stop();
		this.#shareUi.destroy();
		this.#disposeInputs();
		this.#stopFontEvents?.();
		this.#stopFontEvents = undefined;
		this.#webfonts.remove();
		this.#hostFonts.dispose();
		this.#canvas.dispose();
		this.#stopChartPainter?.();
		this.#stopChartPainter = undefined;
		this.#unsubscribe();
		this.#eventUnsubscribe();
		this.controller.destroy();
		this.#root.replaceChildren();
	}
	attributeChangedCallback(name?: string, _old?: string | null, value?: string | null): void {
		if (name === 'theme') {
			if (normalizeVisioThemeMode(value) !== this.#theme.mode) this.#theme.mode = value as never;
			return;
		}
		this.#localizeRibbon();
	}
	/** The Trust Center in the display language, locked while the host set `googleFonts`. */
	#syncTrust(): void {
		this.#profile?.setTrust(
			normalizeVisioLocale(this.#locale()),
			fontDownloadLock(this.#webfonts.option),
		);
	}
	/** Put the File > Options behaviour settings to work on the pieces they govern. */
	#applyBehaviour(): void {
		const behaviour = this.#behaviour;
		// Trust Center: turning downloads on loads the open drawing's fonts, off removes them.
		if (this.#webfonts.readerAllows !== behaviour.allowFontDownloads) {
			this.#webfonts.readerAllows = behaviour.allowFontDownloads;
			void this.#refreshWebfonts();
		}
		this.controller.undoLevels = behaviour.undoLevels;
		this.#commands.showExternalDataAfterImport = behaviour.showExternalDataAfterImport;
		this.#edit.spellcheck = behaviour.checkSpelling;
		this.#edit.autoCorrect = behaviour;
		this.#edit.autoSize = behaviour.autoSizeText;
		this.#mini.enabled = behaviour.miniToolbar;
		this.#livePreview.enabled = behaviour.livePreview;
		this.#recover.configure(behaviour.autoRecover, behaviour.autoRecoverMinutes);
		if (!behaviour.livePreview) this.#livePreview.stop();
		this.#applyTabs();
		this.#localizeRibbon();
		// The title bar is built before the profile exists; it redraws with the first render.
		if (this.#profile) this.#renderTitle();
	}
	/** Hides the tabs the user unticked; a hidden tab cannot stay the open one. */
	#applyTabs(): void {
		const ribbon = this.#toolbar as unknown as HTMLElement & {
			selected: string;
			setTabHidden(tab: string, reason: string, hidden: boolean): void;
		};
		const shown = shownTabs(this.#behaviour, this.#custom.resolved.hiddenTabs);
		for (const [id] of CUSTOMIZABLE_TABS) {
			const hidden = !shown.includes(id);
			ribbon.setTabHidden?.(id, 'options', hidden);
			if (hidden && ribbon.selected === id && shown[0]) ribbon.selected = shown[0];
		}
	}
	/** Says beside the page, for as long as it shows, that shapes or texts are missing from it. */
	#showOmitted(): void {
		const locale = normalizeVisioLocale(this.#locale());
		const text = omissionsOf(this.#canvas.warnings)
			.map((omission) => translateRibbonText(locale, omission))
			.join(' ');
		// Written only when it changes, so that a screen reader says it once for a page.
		if (this.#omitted.textContent === text) return;
		this.#omitted.textContent = text;
		this.#omitted.title = text;
	}
	/** Commands word their messages in English; this one comes from any of them. */
	#announce(message: string): void {
		const say = (text: string) => translateRibbonText(normalizeVisioLocale(this.#locale()), text);
		const kept = message.endsWith(TYPED_TEXT_KEPT);
		this.#keptFor = kept ? this.controller.state.edit.error : undefined;
		this.#announcement = kept
			? `${say(message.slice(0, -TYPED_TEXT_KEPT.length).trimEnd())} ${say(TYPED_TEXT_KEPT)}`
			: TRANSLATED_MESSAGES.has(message) || isEditTooLarge(message)
				? say(message)
				: message;
		this.#status.textContent = this.#announcement;
	}
	/**
	 * The ribbon speaks the `locale` attribute, else the language chosen in Options, else `lang`,
	 * else the page's, else the browser's. A host that sets `locale` itself keeps its choice.
	 */
	#locale(): string {
		return (
			this.getAttribute('locale') ||
			this.#behaviour.displayLanguage ||
			this.lang ||
			this.ownerDocument.documentElement.lang ||
			navigator.language
		);
	}
	/**
	 * The shared theme picks the Japanese, Korean and Chinese interface fonts by this attribute. The
	 * constructor also localizes, and an element may not gain attributes there: it waits for the page.
	 */
	#markLanguage(): void {
		if (this.isConnected) this.dataset.officeLanguage = normalizeVisioLocale(this.#locale());
	}
	#localizeRibbon(): void {
		if (this.#disposed || !this.#overflow) return;
		// Another language's dictionary loads on first use; the ribbon is translated again then.
		const locale = normalizeVisioLocale(this.#locale());
		this.#markLanguage();
		if (!hasVisioRibbonStrings(locale))
			void loadVisioRibbonStrings(locale).then(
				() => this.#localizeRibbon(),
				() => undefined,
			);
		// Translation rewrites tooltips from their full text, so the style is applied afterwards.
		restoreScreenTips(this.#toolbar);
		clearTabNames(this.#toolbar);
		localizeRibbon(this.#toolbar, this.#locale());
		applyRibbonLayout(this.#toolbar);
		const tabMenu = this.#root.querySelector('[data-context-menu="page-tab"]');
		if (tabMenu) localizeWording([tabMenu, ...tabMenu.querySelectorAll('*')], locale);
		const shapes = this.#root.querySelector<HTMLElement>('#shapes-pane');
		if (shapes) setShapesLocale(shapes, this.#locale());
		const shapesStrip = this.#root.querySelector<HTMLButtonElement>('.shapes-strip');
		if (shapesStrip) setShapesStripLocale(shapesStrip, this.#locale());
		this.#backstage?.localize();
		this.#signatures.update(this.controller.state.document?.signatures, this.#locale());
		this.#syncTrust();
		this.#shareUi.relocalize();
		this.#showOmitted();
		applyScreenTips(this.#toolbar, this.#behaviour.screenTips);
		this.#overflow.refit();
	}
	connectedCallback(): void {
		if (this.#disposed) return;
		installOfficeUiThemeFor(this);
		this.#markLanguage();
		// Office Theme: the host's status-bar attribute wins; otherwise the choice saved in Options.
		const savedTheme = readStatusBarTheme();
		if (!this.hasAttribute('status-bar') && savedTheme) this.statusBar = savedTheme;
		if (this.#suspended) this.#disposeInputs = this.#wireInputs();
		this.#suspended = false;
		this.#vba.mount();
		this.#stopFontEvents?.();
		// Faces that finish loading, and host fonts any editor of the page adds or removes.
		this.#stopFontEvents = onFontSetChange(this.ownerDocument.fonts, this.#fontsChanged);
		this.#stopChartPainter?.();
		this.#stopChartPainter = onVisioChartPainter(this.#chartPainterLoaded);
		this.#hostFonts.connect();
		this.#render(this.controller.state);
		this.#accessibility ??= followDrawingAccessibility(
			this.#root,
			this.controller,
			() => normalizeVisioLocale(this.#locale()),
			this.#commands.checkAccessibility,
		);
		this.#live.sync();
	}
	disconnectedCallback(): void {
		if (!this.#disposed) {
			this.#live.stop();
			this.#vba.dispose();
			this.#suspended = true;
			this.#accessibility?.detach();
			this.#accessibility = undefined;
			this.#disposeInputs();
			this.#stopFontEvents?.();
			this.#stopFontEvents = undefined;
			this.#stopChartPainter?.();
			this.#stopChartPainter = undefined;
			this.#hostFonts.disconnect();
			this.controller.cancelLoad();
			this.controller.cancelEdit();
			this.#canvas.dispose();
			this.#canvas.invalidate();
		}
		releaseDetachedStyles(this);
	}
	#wireInputs(): () => void {
		const disposeChrome = this.#chrome.wire();
		const disposeCommands = this.#commands.wire();
		const disposePresentation = this.#presentation.wire();
		const disposePointer = this.#pointer.wire();
		const disposeLineEndpoints = this.#lineEndpoints.wire();
		const disposeControls = this.#controlHandles.wire();
		const disposeRotation = this.#rotationHandle.wire();
		const disposeResize = this.#resizeHandles.wire();
		const disposeBackstage = this.#backstage.wire();
		const disposeMini = this.#mini.wire(this.#viewport);
		const disposePreview = this.#livePreview.wire();
		const disposeRecover = this.#recover.wire(this.ownerDocument);
		const disposeMenus = wireContextMenus(
			this.#root,
			this.#viewport,
			this.controller,
			(x, y, menu) => this.#mini.showAt(x, y, menu),
			(menu, target) => {
				syncVisioHostMenu(menu, target, this.#custom.resolved, this.controller);
				syncShapeActions(menu, target, this.controller, (message) => {
					this.#announce(message);
				});
			},
		);
		const disposePageTabMenu = wirePageTabMenu(this.#root, this.controller);
		const disposeTellMe = wireTellMe(this.#root, () => {
			buildRibbonPanels(this.#toolbar);
			buildAllMenuContent(this.#toolbar);
		});
		const disposeGalleries = wireInlineGalleries(this, this.#root);
		const keyTips = attachKeyTips(this.#root);
		const disposePanZoom = this.#panZoom.wire();
		const disposeSizePosition = this.#sizePosition.wire();
		const disposeInlineSize = this.#inlineSize.wire();
		const disposeProfile = this.#profile.wire();
		// The title bar's Quick Access Toolbar: Save downloads a copy, Undo and Redo use the history.
		const quickAccess = (event: Event): void => {
			const id = (event as CustomEvent<{ command: string }>).detail.command;
			event.stopPropagation();
			if (id === 'save') this.#backstage.download();
			else if (id === 'undo' || id === 'redo') this.#commands.run({ type: 'history', key: id });
		};
		this.#titleBar.addEventListener('office-command', quickAccess);
		const autosave = (event: Event): void => {
			event.stopPropagation();
			this.#live.setEnabled(!this.#live.isEnabled);
		};
		this.#titleBar.addEventListener('office-autosave-toggle', autosave);
		const disposeShare = this.#share.wire();
		const disposeRulers = this.#rulers.wire();
		const disposeStencil = wireStencil(
			this.#root.querySelector('.shapes-pane')!,
			this.#viewport,
			this.controller,
			(message) => {
				this.#announce(message);
			},
		);
		const disposeFind = wireFindBar(this.#findBar, this.controller, () =>
			this.#viewport.focus({ preventScroll: true }),
		);
		// Narrow windows collapse ribbon groups into buttons; add-in tabs are refitted as they change.
		const overflow = wireRibbonOverflow(this.#toolbar);
		const disposeTabCue = wireRibbonTabCue(this.#toolbar);
		this.#overflow = overflow;
		this.#localizeRibbon();
		const disposePanels = watchRibbonPanels(this.#toolbar);
		const disposeReplace = this.#replace.wire();
		const disposeEdit = this.#edit.wire();
		const disposeInputs = wireViewerInputs(
			{
				viewport: this.#viewport,
				zoomSlider: this.#zoomSlider,
				zoom: this.#pointer.zoom,
			},
			this.controller,
			(mode) => this.#fit(mode),
			(message) => {
				this.#announce(message);
			},
			(character) => this.#commands.tool === 'pointer' && this.#edit.start(character),
		);
		return () => {
			disposeChrome();
			disposeCommands();
			disposePresentation();
			disposePointer();
			disposeLineEndpoints();
			disposeControls();
			disposeRotation();
			disposeResize();
			disposeBackstage();
			disposeMenus();
			disposePageTabMenu();
			disposeMini();
			this.#recover.dispose();
			disposePreview();
			disposeRecover();
			disposeTellMe();
			disposeGalleries();
			keyTips.dispose();
			disposePanZoom();
			disposeSizePosition();
			disposeInlineSize();
			disposeProfile();
			this.#titleBar.removeEventListener('office-command', quickAccess);
			this.#titleBar.removeEventListener('office-autosave-toggle', autosave);
			disposeShare();
			disposeRulers();
			disposeStencil();
			disposeFind();
			overflow.destroy();
			disposeTabCue();
			disposePanels();
			this.#overflow = undefined;
			disposeReplace();
			disposeInputs();
			disposeEdit();
		};
	}
	/**
	 * Panels the ribbon built on first show: prepare them as the rest of the ribbon was, then
	 * render, so every module writes its state into the new controls (it skipped them before).
	 */
	#ribbonPanelsBuilt(panels: readonly HTMLElement[]): void {
		if (this.#disposed) return;
		prepareRibbonPanels(panels, {
			root: this.#root,
			ribbon: this.#toolbar,
			screenTips: this.#behaviour.screenTips,
			customization: this.#custom.resolved,
		});
		this.#ribbonGrew();
	}
	/**
	 * Menus that built their items on first open: prepare the items as the ribbon was, then render,
	 * so every module writes its state (checks, availability) into them before the menu shows.
	 */
	#ribbonMenusBuilt(menus: readonly HTMLElement[]): void {
		if (this.#disposed) return;
		prepareRibbonMenus(menus, {
			ribbon: this.#toolbar,
			screenTips: this.#behaviour.screenTips,
			customization: this.#custom.resolved,
		});
		this.#ribbonGrew();
	}
	/** Writes the viewer's state into ribbon controls built after it last wrote it. */
	#ribbonGrew(): void {
		this.#commands.ribbonBuilt();
		this.#chrome.syncRibbon();
		this.#checkCommand('pan-zoom', this.#panZoom.open);
		this.#checkCommand('size-position', this.#sizePosition.open);
		this.#render(this.controller.state);
	}
	/**
	 * Checks every control of a pane command (View's Task Panes item and the format tabs' button),
	 * whichever of them the ribbon has built.
	 */
	#checkCommand(name: string, on: boolean): void {
		for (const control of this.#root.querySelectorAll(`[command="${name}"]`))
			control.setAttribute('checked', String(on));
	}
	#assertAlive(): void {
		if (this.#disposed) throw new Error('The viewer has been destroyed.');
	}
	#render(state: ViewerState): void {
		if (this.#suspended) return;
		const page = state.document?.pages[state.pageIndex];
		// A preview belongs to the drawing it was made from; any real change ends it.
		if (this.#preview && this.#preview.base !== state.document) this.#preview = undefined;
		const changed = this.#canvas.render(
			this.#preview ? { ...state, document: this.#preview.document } : state,
			this.controller.renames,
		);
		const previous = this.#handleState;
		if (state.edit.error && state.edit.error !== previous?.edit.error) giveFeedback('problem');
		this.#accessibility?.touch();
		this.#handleState = state;
		if (state.document && state.document !== previous?.document && this.#webfonts.base() !== null)
			void this.#refreshWebfontsIfChanged();
		if (
			changed ||
			!previous ||
			previous.canEdit !== state.canEdit ||
			previous.zoom !== state.zoom ||
			previous.selectedShape !== state.selectedShape ||
			previous.selectedShapes !== state.selectedShapes ||
			previous.loading !== state.loading ||
			previous.edit.busy !== state.edit.busy ||
			previous.edit.sourceAvailable !== state.edit.sourceAvailable
		) {
			this.#lineEndpoints.render(state);
			this.#controlHandles.render(state);
			this.#rotationHandle.render(state);
			this.#resizeHandles.render(state);
			this.#viewport.toggleAttribute(
				'data-selection-frame',
				!!this.#viewport.querySelector('[data-resize-overlay], [data-line-endpoint]'),
			);
		}
		if (changed) {
			this.#announcement = undefined;
			this.#share.repaint();
		}
		this.#zoomSlider.value = Math.round(state.zoom * 100);
		this.#zoomSlider.disabled = !page;
		this.#renderStatus(state);
		this.#signatures.update(state.document?.signatures, this.#locale());
		this.#renderTitle(state);
		for (const button of this.#root.querySelectorAll<HTMLButtonElement>('[data-action]'))
			button.disabled = !page;
		renderFindBar(this.#findBar, state);
		this.#replace.render(state);
		this.#edit.render(state);
		this.#chrome.render(state);
		this.#commands.render(state);
		renderContextualTabs(this.#toolbar, state);
		if (this.#mini.visible) this.#mini.sync();
		this.#presentation.render(state);
		this.#backstage.render(state);
		this.#pointer.render(state);
		this.#panZoom.render();
		this.#sizePosition.render(state);
		this.#inlineSize.render(state);
		this.#viewport.setAttribute('aria-busy', String(state.loading || state.edit.busy));
		this.#status.textContent = state.loading
			? 'Opening diagram…'
			: state.edit.busy
				? 'Updating diagram…'
				: ((state.error &&
						translateRibbonText(normalizeVisioLocale(this.#locale()), state.error.message)) ??
					(state.edit.error && !(this.#announcement && this.#keptFor === state.edit.error)
						? translateRibbonText(
								normalizeVisioLocale(this.#locale()),
								`Edit rejected: ${editErrorMessage(state.edit.error)}`,
							)
						: undefined) ??
					this.#announcement ??
					'');
		this.#showOmitted();
		// Routine announcements are for assistive technology; errors also show, as Visio's do.
		this.#status.parentElement!.toggleAttribute(
			'data-error',
			!state.loading && !state.edit.busy && !!(state.error ?? state.edit.error),
		);
	}
}
export function registerVisioViewer(): void {
	if (typeof customElements === 'undefined')
		throw new Error('Register the Visio viewer in a browser.');
	defineOnce(customElements, 'visio-viewer', () => VisioViewerElement);
}
declare global {
	interface HTMLElementTagNameMap {
		'visio-viewer': VisioViewerElement;
	}
}
