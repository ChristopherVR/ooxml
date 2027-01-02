import {
	pastedPictures,
	createRemoteValueNotifier,
	applySlidePasteTemplates,
	buildDeckSaveOptions,
	collectAccessibilityIssues,
	commitElementUpdateBatch,
	createBackstagePresentation,
	createDeckReplacement,
	createBlankSlide,
	createCloudDocumentController,
	createEmbeddedFontsSheet,
	createSaveProgressController,
	createEmbeddedOutlineFontsSlot,
	readHostSlidesForSave,
	createPresenterShowGuard,
	clearAutosaveSnapshots,
	clearClosedAutosaveSnapshot,
	createSlidePackageClipboard,
	tableStyleSaveOptions,
	type CompatibilityWarningToast,
	DEFAULT_VIEWER_OPTIONS,
	deleteAutosaveSnapshot,
	describeFontEmbedding,
	endAudienceDisplay,
	insertSlidePaste,
	isEditingAllowed,
	isFeatureEnabled,
	isPendingSlide,
	pendingSlidesIntact,
	slidesToCheck,
	isPanelVisible,
	loadDeckWebfontOutlines,
	loadPresenterSessionDeck,
	makeSlideId,
	remapZoomTargets,
	mayLeaveSlideShow,
	parsePresentationSessionId,
	prepareElementForInsertion,
	pruneExpiredAutosaveSnapshots,
	hasNamedSaveTarget,
	readOnlySessionActions,
	readStoredViewerPrefs,
	reflowSmartArtData,
	focusCurrentRow,
	railHasFocus,
	resolve3DRenderingFlags,
	resolveAllowExternalContent,
	resolveAuthoredSlideRange,
	resolveAutosaveFileKey,
	resolveCloudDocumentView,
	resolveFontDownloadBase,
	resolveGoogleWebfontHref,
	resolveImageResolutionScale,
	resolvePdfExportSettings,
	resolveSlideSizeSelection,
	isSaveCancelled,
	saveFailureMessage,
	shouldClearAutosaveCacheOnClose,
	shouldCommitSmartArtNodeText,
	shouldConfirmExternalHyperlink,
	shouldDiscardAutosaveOnSuccessfulSave,
	slideSpaceElement,
	stepPresenterZoom,
	titleBarLiveView,
	subtitleSettingsFromOptions,
	toggleCaptions,
	THEME_CATALOG,
	withSaveFailureToast,
	NEW_WHILE_SHARED_TOAST,
	createCoachController,
	createDrawingControls,
	gateHostAiBridge,
	HostSlides,
	createNarrationController,
	writeStoredViewerPrefs,
	confirmExternalHyperlinkDialog,
	createPresenterSessionController,
	presenterElapsed,
	presenterSessionHostDeps,
	installSvgIdScope,
	createRibbonDisplayController,
	signatureStatusView,
	signatureLoadNotice,
	SIGNATURE_NOTICE_ID,
} from 'ooxml-ui/pptx';
import type {
	DesignerController,
	PptxSaveAcknowledgement,
	PptxSaveSnapshot,
	CloudDocumentView,
	CloudOpenedFile,
	DocumentStorage,
	EmbeddedFontsSheet,
	ExternalContentView,
	HostFont,
	PptxHostFonts,
	ReadOnlySessionActions,
	SlidePackageClipboard,
	SlidePasteRequest,
	ElementUpdate,
	ElementUpdateOptions,
	PresentationSnapshot,
	PresenterSessionController,
	NarrationStart,
	Rendering3DFlags,
	ResolvedCustomization,
	RibbonAddInTab,
	RibbonDisplayController,
	RibbonDisplayMode,
	RunProgramNotice,
	ThemeCatalogEntry,
	TitleBarLiveView,
	ViewerMode,
	ViewerQuickAccessOptions,
	ViewerTheme,
	ShowSlideArrival,
} from 'ooxml-ui/pptx';
import { mountPowerPointVba, presentationMacrosIdle } from 'ooxml-ui/pptx';
import type { PptxAiBridge } from 'ooxml-ui/pptx/ai/host';
import type { LocaleCatalogEntry } from 'ooxml-ui/pptx/i18n';
/* oxlint-disable eslint/one-var -- pervasive pre-existing pattern in this file
   (many independent short-lived `const`s per handler/method); merging them
   isn't a style choice here. */
import {
	buildThemeColorMap,
	duplicateSlide,
	setSmartArtNodeStyle,
	updateSmartArtNodeText,
} from 'pptx-viewer-core';
import type {
	MasterViewTab,
	ParsedTableStyleMap,
	PptxElement,
	PptxEmbeddedFont,
	PptxHandler,
	PptxSaveFormat,
	PptxSlide,
} from 'pptx-viewer-core';

import type { AiChatMount, AiFocusController } from './ai';
import { createAiFocusController, createVanillaAiBridge, mountAiChat } from './ai';
import { aiAssistants } from './ai-assistant-registry';
import type { ChromeHost, ChromeLifecycle } from './chrome-lifecycle';
import { buildMountChromeDeps, mountChrome, unmountChrome } from './chrome-lifecycle';
import { createCommentReadState } from './comment-read-state';
import { ViewerCustomizationHost } from './customization-host';
import type { ViewerCustomizationLifecycle } from './customization-lifecycle';
import { createViewerCustomizationLifecycle } from './customization-lifecycle';
import { attachDesigner } from './designer';
import type { EditorController } from './editor';
import { createEditorController } from './editor';
import type { HostDialogRequest } from './editor/editor-controller';
import type { ExportLifecycle } from './export-lifecycle';
import { createExportLifecycle } from './export-lifecycle';
import { externalContentView } from './external-content';
import { glyphOutlineFontCache } from './glyph-outline-cache';
import { createViewerHostFonts } from './host-fonts';
import type { Translator } from './i18n';
import { createTranslator } from './i18n';
import { createVanillaLiveDocument } from './live-document';
import { attachLiveShow } from './live-show';
import type { PptxViewerSource } from './load/source';
import type { LoadingController, LoadOptions } from './loading-controller';
import { createLoadingController } from './loading-controller';
import type { ParityWorkflowHost, ParityWorkflows } from './parity-workflows';
import { createParityWorkflows } from './parity-workflows';
import type { PresentationAnnotationsHost } from './presentation-annotations-host';
import { createPresentationAnnotationsHost } from './presentation-annotations-host';
import { applyPresentationThemePreset } from './presentation-theme-controller';
import { createPresenterCaptions, mountResponsivePresenterView } from './presenter';
import type { ResponsivePresenterViewHandle, ResponsivePresenterViewOptions } from './presenter';
import { renderAudienceEffects } from './presenter-console';
import { createRegionSupport } from './region-support';
import type { ElementRendererRegistry } from './render';
import { createLazyChartRegistry, onPptxChartEngine } from './render';
import type { RenderController } from './render-controller';
import { createRenderController } from './render-controller';
import type { RulerController } from './ruler-controller';
import { createRulerController } from './ruler-controller';
import type { SessionControllers } from './session-controllers';
import { createSessionControllers } from './session-controllers';
import { attachShowCaptions } from './show-captions';
import { createStageRedrawHold } from './stage-redraw-hold';
import type { StageRedrawHold } from './stage-redraw-hold';
import type { Store, ViewerState } from './state';
import { createInitialViewerState, createStore } from './state';
import { createStateSync } from './state-sync';
import { isReadOnlyLocked, readOnlySessionStore } from './state/read-only-session';
import { ensureViewerStyles } from './styles';
import { toggleMasterView } from './template-view-control';
import { applyThemeVars } from './theme-apply';
import {
	findThemeCatalogKey,
	resolveAvailableLocales,
	resolveInitialLocale,
	resolveInitialThemeState,
} from './theme-locale-prefs';
import type {
	CollaborationInput,
	CollaborationState,
	ConnectionStatus,
	PptxViewerInstance,
	PptxViewerOptions,
} from './types';
import { mountCanvasContextMenu } from './ui/canvas-context-menu';
import type { CanvasContextMenu } from './ui/canvas-context-menu';
import { rasterizeMountedElement } from './ui/context-menu-format-actions';
import { openDigitalSignaturesDialog } from './ui/digital-signatures-dialog';
import { openDocumentPropertiesDialog } from './ui/document-properties-dialog';
import type { ElementContextMenu } from './ui/element-context-menu';
import { mountElementContextMenu } from './ui/element-context-menu';
import { openFontEmbeddingDialog } from './ui/font-embedding-dialog';
import { openPasswordProtectionDialog } from './ui/password-protection-dialog';
import type { PasteOptionsToolbarHandle } from './ui/paste-options-toolbar';
import { mountPasteOptionsToolbar } from './ui/paste-options-toolbar';
import type { RegionSet, RegionSupport } from './ui/region-set';
import { createRegionSet } from './ui/region-set';
import type { BackstageCloudFiles } from './ui/ribbon/ribbon-types';
import { openSignatureStrippedDialog } from './ui/signature-stripped-dialog';
import { openVersionHistoryPanel } from './ui/version-history-panel';
import type { ViewerControls } from './viewer-controls';
import { createViewerControls } from './viewer-controls';
import type { ViewerOptionsController } from './viewer-options-controller';
import { createViewerOptionsController } from './viewer-options-controller';
import { removeGoogleWebfontsLink, syncGoogleWebfontsLink } from './webfonts';

/** How often a chrome rebuild that waits for the user looks again. */
const CHROME_REBUILD_POLL_MS = 150;

/**
 * The zero-framework PowerPoint viewer. Construct via {@link createPptxViewer}:
 * builds chrome inside `container`, loads `options.source` when given, and
 * re-renders through a tiny reactive store.
 */
export class PptxViewer extends ViewerCustomizationHost implements PptxViewerInstance, ChromeHost {
	// Not `private`: `ChromeHost` (structurally implemented by this class, see
	// `buildMountChromeDeps(this)` below) needs these readable from outside the
	// class body's own methods.
	readonly container: HTMLElement;
	readonly doc: Document;
	readonly options: PptxViewerOptions;
	/** The `fileName` option, or the later name from `setFileName`. */
	private hostFileName: string | undefined;
	readonly store: Store<ViewerState>;
	readonly renderer: RenderController;
	t: Translator;
	/** The viewer's live theme (kept in sync by `setTheme`); read by `ChromeHost` on mount/remount. */
	currentTheme: ViewerTheme | undefined;
	private readonly availableThemes: readonly ThemeCatalogEntry[];
	private readonly availableLocales: readonly LocaleCatalogEntry[];
	private currentThemeKey: string;
	private currentLocale: string;
	/**
	 * The file opened from a File > Open cloud place: its storage, name, recovery key and edit
	 * right apply until another document is loaded (shared `render/cloud-open`).
	 */
	private readonly cloudDocument = createCloudDocumentController();
	/** The progress of a save to the open document's storage, shown by the status bar. */
	private readonly saveProgress = createSaveProgressController();
	private unsubscribeSaveProgress: (() => void) | undefined;
	/** What others store in the open file is shown as it arrives, when its storage has `live`. */
	private readonly live = createVanillaLiveDocument({
		getStore: () => this.store,
		getEditor: () => this.editor,
		getLoading: () => this.loading,
		getLimits: () => this.options.limits,
		root: () => this.lifecycle?.chrome.root ?? null,
		view: () => {
			const { storage, fileName, newDocument } = this.openDocument();
			const state = this.store.get();
			return {
				storage,
				fileName,
				isNew: newDocument !== undefined,
				isShared:
					Boolean(this.options.collaboration) || this.getCollaborationStatus() !== 'disconnected',
				isProtected: state.presentationPassword !== null || state.isPasswordProtected,
				canEdit: state.editable,
				isEnabled: this.sessions.isLiveEnabled(),
			};
		},
		saved: () => {
			this.store.set({ dirty: false });
			this.discardRecoveryAfterHostSave();
		},
		isBusy: () => this.parityWorkflows?.isRehearsing() ?? false,
		options: () => this.optionsController?.optionsStore,
		documents: {
			isPicked: () => this.cloudDocument.isPicked(),
			track: (serialize) => this.cloudDocument.track(serialize),
			savedAs: (fileName) => this.documentSavedAs(fileName),
		},
		translate: (key) => this.t(key),
		onStatus: (status) => this.options.onLiveStatus?.(status),
	});
	/** Repaints the charts drawn before the chart engine had loaded. */
	private unsubscribeChartEngine: (() => void) | undefined;
	lifecycle!: ChromeLifecycle;
	editor!: EditorController;
	protected readonly exporter: ExportLifecycle;
	private readonly loading: LoadingController;
	private readonly vba: ReturnType<typeof mountPowerPointVba>;
	private readonly slidePackageClipboard: SlidePackageClipboard;
	importSlides = (
		source: ArrayBuffer,
		indexes: readonly number[],
		options: import('ooxml-ui/pptx').ReuseSlidesOptions = { useDestinationTheme: false },
	): Promise<void> =>
		this.slidePackageClipboard.importSlides(
			this.store.get().currentSlide + 1,
			source,
			indexes,
			options,
		);
	private readonly registry: ElementRendererRegistry;
	private readonly sessions: SessionControllers;
	private readonly controls: ViewerControls;
	private destroyed = false;
	private releaseSvgIdScope: (() => void) | undefined;
	/**
	 * The presenter and audience windows: the shared presenter session
	 * controller (window, deck hand-over, channel protocol, Swap Displays) that
	 * every binding uses. It owns the snapshot both windows share.
	 */
	private readonly presenterSession: PresenterSessionController;

	private createPresenterSession(): PresenterSessionController {
		return createPresenterSessionController({
			// The host's own hand-off (a sandboxed frame has no IndexedDB or BroadcastChannel).
			...presenterSessionHostDeps(this.options.presenterSession),
			onHandoffError: (error) =>
				this.options.onError?.(this.t('pptx.presenter.audienceHandoffFailed'), error),
			// The audience gets the deck as edited, not as loaded.
			getSource: () => {
				const handler = this.loading.getHandler();
				const sharedSession = this.sessions.getCollaborationState().active;
				return handler ? handler.save(this.store.get().slides, { sharedSession }) : null;
			},
			...this.live.sessionDecks(() => this.options.presenterSession),
			onAudienceSnapshot: (snapshot) => this.renderAudienceMirror(snapshot),
			onAudienceSlide: (index) => this.goToSlide(index),
			onAudienceExit: () => {
				// Close this tab; when the browser refuses, raise the black
				// end-of-slide-show screen. Leaving presentation mode would drop the
				// room into the editor.
				if (endAudienceDisplay(window)) {
					this.store.set({ endOfShow: true });
				}
			},
			// The console's `audience` control flips back to "Open Audience Window".
			onAudienceClosed: () => this.presenterView?.syncSnapshot(),
		});
	}

	private get presenterSnapshot(): PresentationSnapshot {
		return this.presenterSession.getSnapshot().snapshot;
	}
	private presenterView: ResponsivePresenterViewHandle | null = null;
	private detachLiveShow: (() => void) | undefined;
	/** Slide Show > Rehearse with Coach. */
	readonly coach = createCoachController({
		live: this.live,
		root: () => this.lifecycle.chrome.root,
		slides: () => this.store.get().slides,
		startShow: () => {
			this.goToSlide(this.firstShowSlideIndex());
			void this.enterPresentation();
		},
		options: () => this.getResolvedCustomization().coach,
		locale: () => this.getLocale(),
		translate: (key) => this.t(key),
	});
	private readonly narration = createNarrationController({
		live: this.live,
		root: () => this.lifecycle.chrome.root,
		slides: () => this.store.get().slides,
		canvasSize: () => this.store.get().canvasSize,
		canEdit: () => this.canNarrate(),
		startShow: (from) => {
			if (from === 'beginning') {
				this.goToSlide(this.firstShowSlideIndex());
			}
			void this.enterPresentation();
		},
		commitSlides: (slides) => this.editor.commitSlides(slides),
		locale: () => this.getLocale(),
		translate: (key) => this.t(key),
	});
	/** Design > Designer, for the ribbon. */
	readonly designer: DesignerController;
	private pendingChromeRebuild = false;
	private chromeRebuildTimer: ReturnType<typeof setTimeout> | undefined;
	private readonly stageRedraw: StageRedrawHold;
	private showCaptions: ReturnType<typeof attachShowCaptions> | undefined;
	/**
	 * Latch telling the fullscreen handler that the next exit is the audience
	 * popup stealing focus, not the presenter leaving. See
	 * `render/presenter-show-lifecycle`.
	 */
	private readonly presenterShowGuard = createPresenterShowGuard();
	/**
	 * The host's fonts (the `fonts` option, see `./host-fonts`): registered before the first
	 * load, awaited by each load, embedded in PDF exports, disposed with the viewer.
	 */
	private hostFonts: PptxHostFonts | null = null;
	/** The deck's embedded fonts as `@font-face` rules (shared with the other bindings). */
	private embeddedFontsSheet: EmbeddedFontsSheet | null = null;
	private signatureWarningAcknowledged = false;
	private detachSignatureWarning: (() => void) | null = null;
	/** Stops repainting when the outline cache fills in deferred glyph outlines. */
	private detachOutlineFonts: (() => void) | null = null;
	/** Tags in-flight webfont resolutions; only the newest deck may apply its result. */
	private webfontsToken = 0;
	private detachFontDownloads: (() => void) | null = null;
	private detachAccessibilityStatus: (() => void) | null = null;
	private detachExternalContentOption: (() => void) | null = null;
	/** The current deck's fonts in the module-wide glyph-outline cache; released on destroy. */
	private readonly outlineFonts = createEmbeddedOutlineFontsSlot(glyphOutlineFontCache);
	/** Host/user intent is retained while collaboration temporarily disables editing. */
	private requestedEditable = false;
	private requestedReadOnly = false;
	/** The read-only banner's actions over the store (the shared `read-only-session` model). */
	private readonly readOnlyActions: ReadOnlySessionActions;
	private annotations!: PresentationAnnotationsHost;
	private parityWorkflows!: ParityWorkflows;
	private aiChat: AiChatMount | null = null;
	/** Live AI focus controller while `ai` is configured; the canvas menu's AI entries route to it. */
	private aiFocus: AiFocusController | null = null;
	private aiBridge: PptxAiBridge | null = null;
	private hostAiBridge: PptxAiBridge | null = null;
	private readonly hostSlides = new HostSlides(() => this.store.get().deckLoad);
	private contextMenu: ElementContextMenu | null = null;
	/** The empty-canvas (no element hit) sibling of {@link contextMenu}. */
	private canvasContextMenu: CanvasContextMenu | null = null;
	/** Ctrl/Cmd+Alt+V's post-paste follow-up icon strip. */
	private pasteOptionsToolbar: PasteOptionsToolbarHandle | null = null;
	/** View > Rulers strips (ticks, labels, drag-out guides) around the stage. */
	private rulers: RulerController | null = null;
	/** File > Options store + option-driven behavior (undo depth, ribbon, etc.). */
	private optionsController!: ViewerOptionsController;
	/**
	 * The host `allowExternalContent` switch: the option, or the building blocks' live value.
	 * Unset leaves linked content to Trust Center and the security bar.
	 */
	private hostAllowExternalContent: boolean | undefined;
	/** The host's ribbon tabs (`ribbonAddIns` option, `setRibbonAddIns`). */
	private ribbonAddIns: readonly RibbonAddInTab[];
	/** Ribbon Display Options; owned here so the state survives a chrome rebuild. */
	readonly ribbonDisplay: RibbonDisplayController;
	/** The host `customization` option + the imperative API's live edits. */
	protected readonly customization: ViewerCustomizationLifecycle;
	/** Region context + subscription for host-replaced regions (built on first use). */
	private regionSupport: RegionSupport | null = null;
	/** Host-replaced dialog bodies (Options, Share, Broadcast, Print); destroyed with the viewer. */
	private dialogRegions: RegionSet | null = null;
	private chromeRegions: RegionSet | null = null;
	/** Which comments the user has not read; the building blocks do not show it. */
	readonly commentRead: import('ooxml-ui/pptx').CommentReadController | undefined;

	/**
	 * Offered every dialog the editor would open (hyperlink, equation, find) before it opens its
	 * own; true means the host took it. The full viewer keeps its dialogs; the building blocks
	 * override this to raise host requests.
	 */
	protected requestHostDialog(_request: HostDialogRequest): boolean {
		return false;
	}

	/** Whether this viewer shows which comments are new. */
	protected showsUnreadComments(): boolean {
		return true;
	}

	constructor(container: HTMLElement, options: PptxViewerOptions = {}) {
		super();
		this.container = container;
		this.doc = container.ownerDocument;
		// One id scheme for every painted copy of a slide: see `installSvgIdScope`.
		this.releaseSvgIdScope = installSvgIdScope(this.doc);
		this.options = options;
		this.hostFileName = options.fileName;
		this.presenterSession = this.createPresenterSession();
		this.hostAllowExternalContent = options.allowExternalContent;
		this.customization = createViewerCustomizationLifecycle(options);
		this.ribbonAddIns = options.ribbonAddIns ?? [];
		this.ribbonDisplay = createRibbonDisplayController({
			initial: options.ribbonDisplay,
			onChange: (mode) => this.options.onRibbonDisplayChange?.(mode),
			onQuickAccessVisibleChange: (visible) =>
				this.optionsController?.optionsStore.setValue('quickAccess', 'visible', visible),
		});
		// `readOnly` is AND-ed in: it can only take editing away.
		this.requestedEditable = options.editable ?? false;
		this.requestedReadOnly = Boolean(options.readOnly);
		const storedPrefs = readStoredViewerPrefs();
		this.availableThemes = options.availableThemes ?? THEME_CATALOG;
		this.availableLocales = resolveAvailableLocales(options);
		const themeState = resolveInitialThemeState(
			options,
			storedPrefs.themeKey,
			this.availableThemes,
		);
		this.currentThemeKey = themeState.key;
		this.currentTheme = themeState.theme;
		this.currentLocale = resolveInitialLocale(
			options,
			storedPrefs.localeCode,
			this.availableLocales,
		);
		this.t = createTranslator(this.currentLocale, options.messages);
		this.unsubscribeSaveProgress = this.saveProgress.subscribe(() =>
			this.lifecycle?.chrome.statusBar?.setSaveProgress(this.saveProgress.getSnapshot()),
		);
		// The chart engine loads with the first deck that has a chart (or a chart's first
		// paint); charts drawn before it arrives repaint when it does.
		this.registry = options.registry ?? createLazyChartRegistry();
		this.unsubscribeChartEngine = onPptxChartEngine(() => {
			if (!this.destroyed) {
				this.renderer.renderThumbnails();
				this.stageRedraw.request();
			}
		});
		this.store = createStore<ViewerState>(
			createInitialViewerState(options.inspectorInitiallyOpen),
			// Every write to the slides obeys the rules of a deck that opened before it had parsed.
			(state, patch) => {
				if (!patch.slides || !this.loading) return patch;
				const slides = this.loading.acceptSlides(state.slides, patch.slides);
				if (slides === patch.slides) return patch;
				return slides === state.slides ? {} : { ...patch, slides };
			},
		);
		this.vba = mountPowerPointVba(container, {
			name: () => this.getFileName(),
			locale: () => this.getLocale(),
			readOnly: () => !this.canMutate(),
			slides: () => this.getSlides(),
			editingText: () => !!this.container.querySelector('[data-inline-editor]'),
			updateElements: (updates) => this.updateElements(updates),
			activeContent: () => this.customization.getResolved().activeContent,
			onChange: () => {
				this.store.set({ dirty: true });
				options.onChange?.();
			},
		});
		this.store.subscribe((state) => {
			if (!this.destroyed)
				this.vba.document(
					state.loading || state.deckLoading || state.error ? null : this.loading?.getHandler(),
				);
		});
		this.readOnlyActions = readOnlySessionActions(readOnlySessionStore(this.store), {
			recommendation: () => this.store.get().readOnlyRecommendation,
			modifyVerifier: () => this.store.get().modifyVerifier,
		});
		this.loading = createLoadingController({
			options,
			store: this.store,
			getRoot: () => this.lifecycle?.chrome.root,
			doc: this.doc,
			getTranslator: () => this.t,
			getLocale: () => this.currentLocale,
			getEditor: () => this.editor,
			getCopyTarget: () => {
				const view = this.documentView();
				return { sourceName: view.fileName ?? view.filePath, storage: view.storage };
			},
			isCollaborating: () =>
				Boolean(options.collaboration) || this.getCollaborationStatus() !== 'disconnected',
			// Late-joiner bootstrap protection: bracket the load commit so an
			// active collaboration session can suppress publishing the parsed
			// deck and instead re-adopt the room's slides when the shared doc
			// already has content (`this.sessions` is constructed later, hence
			// the lazy optional access).
			onContentApplying: (origin) => this.sessions?.beginCollaborationContentLoad(origin),
			getPackageBackingSession: () => this.sessions?.getPackageBackingSession(),
			onContentApplied: (origin, backingOnly) => {
				if (!backingOnly) this.sessions?.notifyCollaborationContentLoaded(origin);
				if (origin !== 'bootstrap') {
					return;
				}
				// A source supplied when mounting is meant to open directly into the
				// deck. The File backstage is the initial shell, so without this the
				// successful load remains hidden behind it until the host reaches into
				// our private DOM and clicks the Back button.
				this.lifecycle?.chrome.ribbon?.showDefaultTab();
			},
			getGoogleFontsBase: () => this.googleFontsBase(),
			getHostFonts: () => this.hostFonts,
			shouldOpenProtectedView: () => this.optionsController?.isProtectedView() ?? false,
			setEditableForLoad: (editable) => this.setEditable(editable),
			onLoaded: () => this.replacement.loaded(),
			onEditable: () => this.replacement.editable(!this.documentView().storage),
			sessionRecovery: () =>
				Boolean(this.sessions?.isAutosavePreferred()) &&
				this.store.get().editable &&
				Boolean(this.autosaveFilePath()) &&
				!this.documentView().storage,
		});
		this.stageRedraw = createStageRedrawHold({
			container: this.container,
			getStageWrap: () => this.lifecycle.chrome.stageWrap,
			redraw: () => this.renderer.renderStage(),
		});
		this.commentRead = this.showsUnreadComments()
			? createCommentReadState({
					store: this.store,
					root: () => this.lifecycle?.chrome.root,
					authorName: options.authorName,
					customization: () => this.customization.getResolved(),
					options: () => this.optionsController?.getOptions(),
					translate: (key, params) => this.t(key, params),
				})
			: undefined;
		this.renderer = createRenderController({
			isNewComment: () => this.commentRead?.getSnapshot().isNewThread,
			doc: this.doc,
			store: this.store,
			registry: this.registry,
			getChrome: () => this.lifecycle.chrome,
			getTranslator: () => this.t,
			getFitOptions: () => this.options,
			getPackagePictureHandler: () =>
				!this.destroyed && this.sessions?.usesPackageBackedMedia()
					? this.loading.getHandler()
					: null,
			onPackagePicturesReady: () => {
				this.stageRedraw.request();
				this.presenterView?.syncSlide();
				this.renderLocalPresenterEffects();
			},
			getSmartArt3D: () => this.effective3DFlags().smartArt3D,
			getSurfaceChart3D: () => this.effective3DFlags().surfaceChart3D,
			getBarChart3D: () => this.effective3DFlags().barChart3D,
			getLineChart3D: () => this.effective3DFlags().lineChart3D,
			getAreaChart3D: () => this.effective3DFlags().areaChart3D,
			getPieChart3D: () => this.effective3DFlags().pieChart3D,
			getLinkedContentAllowed: () => this.linkedContentAllowed(),
			// Read lazily: the options controller is constructed further down.
			getElementRenderErrorHandler: () => this.options.onElementRenderError,
			getPixelateMosaicAnimation: () =>
				this.optionsController?.getOptions().advanced.pixelateMosaicAnimation ?? false,
			onHandoutSlidesPerPageChange: (count) => this.editor?.setHandoutSlidesPerPage(count),
			onMasterBackgroundColorChange: (color) =>
				this.editor?.getEditActions().setSlideBackgroundColor(color),
			onMasterCrudAction: (id) =>
				void this.editor?.getEditActions().masterView.runMasterViewCrudAction(id),
			onSectionToggle: (sectionId) =>
				this.editor?.getEditActions().sections.toggleSection(sectionId),
			onSectionRename: (sectionId, name) =>
				this.editor?.getEditActions().sections.renameSection(sectionId, name),
			onSectionDelete: (sectionId) =>
				this.editor?.getEditActions().sections.deleteSection(sectionId),
			onSectionMove: (sectionId, direction) =>
				this.editor?.getEditActions().sections.moveSection(sectionId, direction),
			onSectionAddAfter: (slideIndex) =>
				this.editor
					?.getEditActions()
					.sections.addSection(this.t('pptx.sections.defaultName'), slideIndex),
			onZoomClick: (target) => this.controls.navigateToZoomTarget(target),
			onCommentMarkerClick: () => this.parityWorkflows.openComments(),
			// Both on-canvas SmartArt commits reflow the cached drawing shapes when
			// the edit cleared them, as React does: a node-style change clears
			// them, and without the reflow the diagram silently dropped from
			// PowerPoint's cached `dsp` geometry to the family approximation. The
			// reflow is a no-op while the cached drawing survives (a text edit
			// patches it in place), so the cached-drawing-wins order is unchanged.
			onSmartArtNodeTextChange: (element, nodeId, text) => {
				if (
					element.type !== 'smartArt' ||
					!element.smartArtData ||
					!shouldCommitSmartArtNodeText(element.smartArtData, nodeId, text)
				) {
					return;
				}
				const next = updateSmartArtNodeText(element.smartArtData, nodeId, text);
				const box = { width: element.width, height: element.height };
				this.editor?.applyElementPatch(element.id, {
					smartArtData: reflowSmartArtData(next, element.id, box),
				});
			},
			onSmartArtNodeFillChange: (element, nodeId, fill) => {
				if (element.type !== 'smartArt' || !element.smartArtData) {
					return;
				}
				const next = setSmartArtNodeStyle(element.smartArtData, nodeId, { fillColor: fill });
				if (next !== element.smartArtData) {
					const box = { width: element.width, height: element.height };
					this.editor?.applyElementPatch(element.id, {
						smartArtData: reflowSmartArtData(next, element.id, box),
					});
				}
			},
			onChartPointChange: (element, chartData) => {
				if (element.type !== 'chart') {
					return;
				}
				this.editor?.applyElementPatch(element.id, { chartData });
			},
			onTableResizeColumns: (element, widths) => {
				if (element.type !== 'table' || !element.tableData) {
					return;
				}
				this.editor?.applyElementPatch(element.id, {
					tableData: { ...element.tableData, columnWidths: widths },
				});
			},
			onTableResizeRow: (element, rowIndex, height) => {
				if (element.type !== 'table' || !element.tableData) {
					return;
				}
				const rows = element.tableData.rows.map((row, index) =>
					index === rowIndex ? { ...row, height } : row,
				);
				this.editor?.applyElementPatch(element.id, {
					tableData: { ...element.tableData, rows },
				});
			},
			onChartPartSelect: (element, part) => {
				this.store.set({ chartPartSelection: { elementId: element.id, part } });
			},
			onStageRendered: () => {
				this.editor?.onStageRendered();
				this.sessions?.onStageRendered();
				// The stage wrap's children are replaced on every stage render, so
				// the ruler strips have to be re-attached here.
				this.rulers?.sync();
				this.annotations?.sync(this.presenterSnapshot);
				// The stage wrap's children were replaced, the audience's mirrored
				// ink and laser with them.
				if (this.presenterSession.getSnapshot().role === 'audience') {
					this.renderAudienceMirror(this.presenterSnapshot);
				}
			},
		});
		this.controls = createViewerControls(
			this.store,
			this.renderer,
			() => {
				void this.exitPresentation();
			},
			// Read lazily: the options controller is constructed further down.
			() => this.optionsController?.getOptions().advanced.slideShowEndWithBlackSlide,
		);

		ensureViewerStyles(this.doc);
		this.hostFonts = createViewerHostFonts(this.doc, this.store, options.fonts);
		// Before the chrome: the ribbon is handed it.
		this.designer = attachDesigner({
			store: this.store,
			getEditor: () => this.editor,
			comments: {
				isOpen: () =>
					this.lifecycle.chrome.root.querySelector('[data-pptx-comments-panel]') !== null,
				// Only ever told to change: this toggles.
				setOpen: () => this.parityWorkflows.openComments(true),
			},
			root: () => this.lifecycle.chrome.root,
			options: () => this.getResolvedCustomization().designer,
			locale: () => this.getLocale(),
			translate: (key) => this.t(key),
		});
		this.lifecycle = mountChrome(buildMountChromeDeps(this));
		this.lifecycle.chrome.ribbon?.setRibbonAddIns(this.ribbonAddIns);
		this.lifecycle.chrome.ribbon?.syncRibbonDisplay();
		// The macro-format rows (File > Save As, the overflow menu) follow the open deck.
		this.lifecycle.chrome.ribbon?.setHasMacros(this.store.get().hasMacros);
		this.cloudDocument.subscribe(() => {
			this.showSavedName();
			this.syncLive();
		});
		this.live.subscribe(() => this.lifecycle.chrome.titleBar?.refreshLive());
		this.editor = createEditorController({
			doc: this.doc,
			store: this.store,
			getChrome: () => this.lifecycle.chrome,
			getTranslator: () => this.t,
			getDialogRegions: () => this.getDialogRegions(),
			getScale: () => this.renderer.effectiveScale(),
			getStorage: () => this.documentView().storage,
			getSourceName: () => this.getFileName(),
			deck: this.replacement,
			afterSave: (format) => this.afterSuccessfulSave(format),
			onSaveNotice: (toast) =>
				this.store.set({
					compatToasts: [toast, ...this.store.get().compatToasts.filter((t) => t.id !== toast.id)],
				}),
			discardRecoveryOnHostSave: () => this.discardRecoveryAfterHostSave(),
			cloudDocument: this.cloudDocument,
			getHandler: () => this.loading.getHandler(),
			isSharedSession: () => this.sessions.getCollaborationState().active,
			whenDeckLoaded: () => this.whenWhole(),
			progressiveDeck: () => this.loading.progressiveDeck(),
			getRoomSlidesForSave: () => readHostSlidesForSave(this.sessions?.getExternalSessionDoc()),
			setHandler: (handler, keepPrevious) => this.loading.setHandler(handler, keepPrevious),
			commentRead: this.commentRead,
			getUserName: () =>
				options.authorName || this.optionsController?.getOptions().general.userName,
			getListConversionScope: () => this.options.listConversionScope,
			transformCommittedText: (text, previous) =>
				this.optionsController?.transformCommittedText(text, previous) ?? text,
			onChange: () => {
				options.onChange?.();
				this.emitContentChange();
			},
			onNotesUpdate: (notes) => options.onNotesUpdate?.(notes),
			onCursorMove: (x, y) => this.sessions.setCollaborationCursor(x, y),
			onInlineTextInput: (elementId, text) =>
				this.sessions.publishCollaborationInlineText(elementId, text),
			getLivePatcher: () => this.sessions.getCollaborationLivePatcher(),
			flushInlineTextInput: () => this.sessions.flushCollaborationLivePatch(),
			getKeyboardCustomization: () => this.customization.getResolved().keyboard,
			getCustomization: () => this.customization.getResolved(),
			getProofingOptions: () => this.optionsController?.getOptions().proofing,
			requestHostDialog: (request) => this.requestHostDialog(request),
		});
		this.editor.attachChrome();
		this.commentRead?.subscribe(() => this.renderer.showNewComments());
		this.rulers = createRulerController({
			doc: this.doc,
			store: this.store,
			getStageWrap: () => this.lifecycle?.chrome.stageWrap ?? null,
			getScale: () => this.renderer.effectiveScale(),
			getUnit: () => options.rulerUnit ?? 'inches',
			onCreateGuide: (axis, position) => this.editor?.getEditActions().addGuide(axis, position),
		});
		this.annotations = createPresentationAnnotationsHost({
			doc: this.doc,
			t: this.t,
			store: this.store,
			editor: this.editor,
			getStageWrap: () => this.presenterView?.annotationStage ?? this.lifecycle.chrome.stageWrap,
			isAudience: () => this.isAudienceDisplay(),
			getSnapshot: () => this.presenterSnapshot,
			updateSnapshot: (patch) => this.updatePresenterSnapshot(patch),
			// Read lazily: the options controller is constructed further down.
			shouldPromptKeepAnnotations: () =>
				this.optionsController?.getOptions().advanced.slideShowPromptKeepInkAnnotations ?? true,
			canEdit: () => this.canMutate(),
		});
		const notify = (toast: CompatibilityWarningToast): void =>
			this.store.set({
				compatToasts: [toast, ...this.store.get().compatToasts.filter((t) => t.id !== toast.id)],
			});
		this.detachLiveShow = attachLiveShow({
			live: this.live,
			store: this.store,
			session: this.presenterSession,
			playback: this.renderer.presentationPlayback,
			annotations: this.annotations,
			root: () => this.lifecycle.chrome.root,
			endShow: () => void this.exitPresentation(),
		});
		this.showCaptions = attachShowCaptions({
			store: this.store,
			captions: createPresenterCaptions({
				settings: () => subtitleSettingsFromOptions(this.optionsController.getOptions()),
				doc: this.doc,
				getTranslator: () => this.t,
				emit: (patch) => this.updatePresenterSnapshot(patch),
			}),
			getCustomization: () => this.getResolvedCustomization(),
			hasRoom: () => !this.isAudienceDisplay() && !this.presenterView?.isMobile,
		});
		this.exporter = createExportLifecycle({
			doc: this.doc,
			container: this.container,
			getModalHost: () => this.lifecycle.chrome.root,
			whenDeckLoaded: () => this.whenWhole(),
			store: this.store,
			registry: this.registry,
			getTranslator: () => this.t,
			getSmartArt3D: () => this.effective3DFlags().smartArt3D,
			getSurfaceChart3D: () => this.effective3DFlags().surfaceChart3D,
			getBarChart3D: () => this.effective3DFlags().barChart3D,
			getLineChart3D: () => this.effective3DFlags().lineChart3D,
			getAreaChart3D: () => this.effective3DFlags().areaChart3D,
			getPieChart3D: () => this.effective3DFlags().pieChart3D,
			getLinkedContentAllowed: () => this.linkedContentAllowed(),
			getImageResolutionScale: () =>
				resolveImageResolutionScale(this.optionsController.getOptions()),
			getIncludeHiddenSlides: () => this.optionsController.getOptions().advanced.printHiddenSlides,
			getPrintHighQuality: () => this.optionsController.getOptions().advanced.printHighQuality,
			getPdfExportSettings: () => resolvePdfExportSettings(this.optionsController.getOptions()),
			getFileName: () => this.documentView().fileName,
			getHostFonts: () => this.hostFonts,
			onPdfExportReport: (result) => this.options.onPdfExportReport?.(result),
			notify,
			dismissNotice: (id) =>
				this.store.set({
					compatToasts: this.store.get().compatToasts.filter((t) => t.id !== id),
				}),
		});
		// File > Options controller: owns the persisted options store and turns
		// option values into behavior. Created before the parity workflows (which
		// open the Options dialog against its store) and the chrome; its host
		// methods read `this.*` lazily and are only exercised by `applyAll()`
		// after every subsystem below exists.
		this.optionsController = createViewerOptionsController(
			{
				store: this.store,
				root: () => this.lifecycle?.chrome.root ?? null,
				// The options model stores the user's PREFERENCE, so it is compared
				// against the preference, not against what the host ceiling and the
				// read-only gate currently allow to actually run.
				isAutosaveEnabled: () => this.sessions?.isAutosavePreferred() ?? true,
				setAutosaveEnabled: (enabled) => this.setAutosaveEnabled(enabled),
				// Re-read every time the debounce timer is armed, so an AutoRecover
				// cadence change applies without rebuilding the viewer.
				setAutosaveIntervalMs: (ms) => this.sessions?.setAutosaveIntervalMs(ms),
				setHistoryDepth: (depth) => this.editor?.setHistoryDepth(depth),
				setRibbonHiddenTabs: (tabIds, tabLayout) =>
					this.lifecycle?.chrome.ribbon?.setHiddenOptionTabs(tabIds, tabLayout),
				setRibbonAutoCollapse: (enabled) => this.ribbonDisplay.setAutoCollapse(enabled),
				setSearchCollapsed: (collapsed) =>
					this.lifecycle?.chrome.titleBar?.setSearchCollapsed(collapsed),
				refreshQuickAccess: () => {
					const qat = this.getQuickAccessOptions();
					this.ribbonDisplay.setQuickAccessVisible(qat.visible);
					this.ribbonDisplay.setQuickAccessAvailable(
						isPanelVisible(this.customization.getResolved(), 'quickAccessToolbar'),
					);
					this.lifecycle?.chrome.titleBar?.refreshQuickAccess();
					this.lifecycle?.chrome.setQuickAccessPosition(qat.position);
				},
				applyScreenTips: () =>
					this.lifecycle?.chrome.ribbon?.applyScreenTips((label) =>
						this.optionsController.screenTip(label),
					),
				renderStage: () => this.renderer.renderStage(),
			},
			// Seed the AutoSave preference from the constructor option so persisted
			// values (if any) override it. The default is ON: the host option is a
			// policy CEILING, not the preference, so only `autosave: false` turns
			// recovery snapshots off (see `render/autosave-policy` in shared).
			{ initial: { save: { autoSave: options.autosave ?? true } } },
		);
		this.slidePackageClipboard = createSlidePackageClipboard({
			getCollaborationDoc: () => this.sessions.getExternalSessionDoc(),
			getSnapshot: () => {
				const handler = this.loading.getHandler(),
					state = this.store.get();
				return handler
					? {
							handler,
							slides: state.slides,
							templateElementsBySlideId: state.templateElementsBySlideId,
							editable: state.editable,
							allowExternalImages: resolveAllowExternalContent(
								this.options.allowExternalContent,
								this.optionsController.getOptions(),
							),
							tableStyles: tableStyleSaveOptions({
								tableStyleMap: state.tableStyleMap,
								tableStylesDefaultId: state.tableStylesDefaultId,
								tableStylesToDelete: state.tableStylesToDelete,
							}),
						}
					: null;
			},
			notify,
			commit: (result) => {
				const mediaDataUrls = this.store.get().mediaDataUrls;
				for (const [path, url] of result.mediaUrls) {
					mediaDataUrls.set(path, url);
				}
				this.editor.commitSlides(result.slides, result.insertAt);
				// After the commit: its undo step keeps the package the paste replaces.
				this.loading.setHandler(result.handler, true);
				this.store.set({
					templateElementsBySlideId: result.templateElementsBySlideId,
					slideMasters: result.data.slideMasters ?? [],
					themeOptions: result.data.themeOptions ?? [],
					notesMaster: result.data.notesMaster,
					commentAuthors: result.data.commentAuthors ?? [],
					modernCommentAuthors: result.data.modernCommentAuthors ?? [],
					...result.tableStyles,
					...(result.embeddedFonts && {
						embeddedFonts: result.embeddedFonts,
						embedFonts: describeFontEmbedding(result.embeddedFonts.map((font) => font.name))
							.initialEnabled,
					}),
					mediaDataUrls,
				});
			},
		});
		const parityWorkflowHost: ParityWorkflowHost = {
			slidePackageClipboard: this.slidePackageClipboard,
			getDeck: () => this.loading.getHandler(),
			doc: this.doc,
			t: this.t,
			store: this.store,
			editor: this.editor,
			optionsStore: this.optionsController.optionsStore,
			keepSlidesUpdated: this.live.keepUpdated,
			allowExternalContent: this.options.allowExternalContent,
			clearOptionsCache: () => this.clearOptionsCache(),
			registerCustomFont: (family) => {
				const current = this.store.get().customFontFamilies;
				if (!current.includes(family)) {
					this.store.set({ customFontFamilies: [...current, family] });
				}
			},
			aiEnabled: false,
			getCustomization: () => this.customization.getResolved(),
			getHiddenActions: () => this.getChromeOptions().hiddenActions,
			regions: this.getDialogRegions(),
			root: () => this.lifecycle.chrome.root,
			setAutosaveEnabled: (enabled) => this.setAutosaveEnabled(enabled),
			print: (printOptions) => this.print(printOptions),
			goToSlide: (index) => this.goToSlide(index),
			getLinkedContentAllowed: () => this.linkedContentAllowed(),
			renderSlideNode: (slide, scale) => this.renderer.renderSlideNode(slide, scale),
			enterPresentation: () => this.enterPresentation(),
			setTheme: (theme) => this.setTheme(theme),
			setLocale: (locale) => this.setLocale(locale),
			getThemeState: () => ({ key: this.currentThemeKey, catalog: this.availableThemes }),
			getLocaleState: () => ({ code: this.currentLocale, catalog: this.availableLocales }),
			slideOps: {
				duplicateSlides: (indexes) => this.duplicateSlides(indexes),
				pasteSlides: (request) => this.pasteSlides(request),
				deleteSlides: (indexes) => this.deleteSlides(indexes),
				toggleHideSlides: (indexes) => this.toggleHideSlides(indexes),
				moveSlide: (from, to) => this.moveSlide(from, to),
			},
			getAddinStatus: () => {
				const rendering3D = !this.optionsController.getOptions().advanced.disable3DRendering;
				return {
					smartArt3d: rendering3D,
					model3d: rendering3D,
					collaboration: this.getCollaborationStatus() === 'connected',
				};
			},
		};
		// `t` needs to be a live getter (not the value copy above): `setLocale`
		// reassigns `this.t` on every language switch, and parityWorkflows'
		// dialogs (including Options itself) must read the current translator
		// each time they open, not whatever was active when this host was built.
		Object.defineProperty(parityWorkflowHost, 't', { get: () => this.t });
		Object.defineProperty(parityWorkflowHost, 'aiEnabled', {
			get: () => this.customization.isAiEnabled(),
		});
		this.parityWorkflows = createParityWorkflows(parityWorkflowHost);
		this.setupContextMenu();
		this.pasteOptionsToolbar = mountPasteOptionsToolbar({
			doc: this.doc,
			store: this.store,
			getTranslator: () => this.t,
			onChoose: (format) => {
				const pasted = this.store.get().pasteOptionsToolbar;
				this.store.set({ pasteOptionsToolbar: null });
				if (!pasted) {
					return;
				}
				if (format === 'picture') {
					void pastedPictures(pasted, (id) => rasterizeMountedElement(this.doc, id)).then(
						(pictures) => this.editor.getEditActions().replaceElements(pictures),
					);
					return;
				}
				this.editor.getEditActions().reformatPasted(pasted, format);
			},
		});
		if (this.effectiveEditable()) {
			this.store.set({ editable: true });
			this.editor.setEditable(true);
		}
		this.store.subscribe(
			createStateSync({
				getChrome: () => this.lifecycle.chrome,
				renderer: this.renderer,
				callbacks: options,
				requestStageRedraw: () => this.stageRedraw.request(),
				externalContentBarInChrome: (state) =>
					this.showsExternalContentBar() && this.externalContentViewOf(state).barVisible,
			}),
		);
		// Values a collaboration peer sent that were left out: one toast per new
		// rejection, however the slides were adopted from the room.
		const remoteValueNotice = createRemoteValueNotifier();
		this.store.subscribe((state, previous) => {
			const toast = state.slides === previous.slides ? undefined : remoteValueNotice(state.slides);
			if (toast) {
				this.store.set({
					compatToasts: [toast, ...state.compatToasts.filter((entry) => entry.id !== toast.id)],
				});
			}
		});
		this.store.subscribe((state, previous) => {
			if (state.slides !== previous.slides) {
				this.syncAccessibilityStatus();
			}
		});
		this.store.subscribe((state, previous) => {
			if (this.presenterSession.getSnapshot().role === 'presenter') {
				this.presenterSession.updateSnapshot({ slideIndex: state.currentSlide });
			}
			if (previous.presenting && !state.presenting) {
				void this.annotations.finish();
				this.closePresenterView();
				if (this.pendingChromeRebuild) {
					this.rebuildChrome();
				}
			}
			// The console paints its own copy of the current slide, the next-slide
			// preview and the notes, none of which the stage renderer touches.
			if (state.currentSlide !== previous.currentSlide || state.slides !== previous.slides) {
				this.presenterView?.syncSlide();
				this.renderLocalPresenterEffects();
			} else if (state.presenting !== previous.presenting) {
				this.renderLocalPresenterEffects();
			}
			this.annotations.sync(this.presenterSnapshot);
		});
		this.detachSignatureWarning = this.store.subscribe((state, previous) => {
			if (!state.dirty || previous.dirty || this.signatureWarningAcknowledged) {
				return;
			}
			const view = signatureStatusView(state.signatures, this.currentLocale);
			if (view.present) {
				this.signatureWarningAcknowledged = true;
				openSignatureStrippedDialog(this.doc, this.t, view.count, this.getDialogRegions());
			}
		});
		this.detachOutlineFonts = glyphOutlineFontCache.subscribe(() => {
			this.store.set({ outlineFontsTick: this.store.get().outlineFontsTick + 1 });
		});
		// Fetch Google-served webfonts for referenced families that are neither
		// installed nor embedded (Microsoft 365 "cloud fonts" have no browser
		// equivalent); re-evaluated only when the inputs actually change, since
		// resolving walks every text segment of the deck. The catalogue lookup is
		// session-cached and asynchronous, so each run is tagged and a
		// superseded deck's late result never applies.
		this.store.subscribe((state, previous) => {
			if (state.slides === previous.slides && state.embeddedFonts === previous.embeddedFonts) {
				return;
			}
			// Register this deck's embedded fonts' real outlines (see
			// glyph-outline-cache.ts) for WordArt envelope glyph-outline
			// warping. Synchronous, before the async webfont work below, so an
			// embedded font is outline-warpable as soon as the font parser,
			// loaded on the first envelope glyph that needs it, is ready (the
			// cache subscription above repaints then). A new list releases the
			// previous deck's fonts.
			this.outlineFonts.set(state.embeddedFonts);
			this.embeddedFontsSheet ??= createEmbeddedFontsSheet(this.doc, 'pptx-vanilla-embedded-fonts');
			this.embeddedFontsSheet.set(state.embeddedFonts);
			this.syncWebfonts(state.slides, state.embeddedFonts);
		});
		this.sessions = createSessionControllers({
			doc: this.doc,
			store: this.store,
			options,
			getHandler: () => this.loading.getHandler(),
			whenDeckLoaded: () => this.loading.whenDeckLoaded(),
			getHistory: () => this.editor?.history,
			// Session-level save options (view properties, table styles, tags, deck
			// properties, ...), built the same way as `editor.save`, so an owner's
			// write-back file no longer drops every session-level edit outside
			// `slides`.
			getSaveOptions: () => {
				const state = this.store.get();
				return buildDeckSaveOptions({
					headerFooter: state.headerFooter,
					presentationProperties: state.presentationProperties,
					viewProperties: state.viewProperties,
					customShows: state.customShows,
					sections: state.sections,
					coreProperties: state.coreProperties,
					appProperties: state.appProperties,
					customProperties: state.customProperties,
					tagCollections: state.tagCollections,
					slideMasters: state.slideMasters,
					notesMaster: state.notesMaster,
					handoutMaster: state.handoutMaster,
					slideSize: resolveSlideSizeSelection({
						current: state.slideSize,
						canvas: state.canvasSize,
					}).size,
					firstSlideNumber: state.firstSlideNumber,
					tableStyleMap: state.tableStyleMap,
					tableStylesDefaultId: state.tableStylesDefaultId,
					tableStylesToDelete: state.tableStylesToDelete,
					embedFonts: state.embedFonts,
				});
			},
			getChrome: () => this.lifecycle.chrome,
			getTranslator: () => this.t,
			getScale: () => this.renderer.effectiveScale(),
			setEditable: (editable) => this.setEditable(editable),
			onCollaborationStateChange: () => this.syncLive(),
			onCollaborationReadOnlyChange: () => this.applyEditable(this.effectiveEditable()),
			goToSlide: (index) => this.controls.goToSlide(index),
			// Restoring a crash-recovery snapshot re-enters the normal load path,
			// exactly as `openRecentFile` does, except it is the SAME document the
			// user was already editing (not a new one), so Protected View does not
			// apply to it.
			loadFile: (bytes) => this.loadDocument(bytes, { skipProtectedView: true }),
			// A file opened from a cloud place recovers to its own storage and key.
			getDocument: () => {
				const view = this.documentView();
				return {
					storage: view.storage,
					filePath: this.autosaveFilePath(),
					fileName: view.fileName,
				};
			},
			// Options > General > "Initials": explicit override for the Share
			// dialog's local-user avatar-circle fallback (see `getUserInitials`
			// in `collaboration-active-session.ts`).
			getUserInitials: () => this.optionsController?.getOptions().general.userInitials,
			getRegions: () => this.getDialogRegions(),
			getHiddenActions: () => this.getChromeOptions().hiddenActions,
			isShareAvailable: () => this.customization.isDialogAvailable('share'),
		});
		this.store.subscribe(() => this.syncLive());
		// Host locks/defaults reach the options store before its first apply; a
		// later customisation change rebuilds the chrome the way `setLocale` does.
		this.customization.bind(this.optionsController.optionsStore, () => {
			// `capabilities.edit` can flip the effective edit state live.
			this.applyEditable(this.effectiveEditable());
			this.rebuildChromeWhenIdle();
		});
		// Leave out the commands that need a whole deck while one still parses.
		this.store.subscribe((state, previous) => {
			if (state.deckLoading !== previous.deckLoading) {
				this.customization.controller.setDeckLoading(state.deckLoading);
			}
		});
		// Every subsystem the options controller drives now exists: apply the
		// persisted File > Options values (undo depth, ribbon visibility, root
		// classes, ScreenTips, etc.) for the first time.
		this.optionsController.applyAll();
		this.commentRead?.sync();
		// Trust Center > "Allow external content" applies to the open deck at once.
		this.detachExternalContentOption = this.optionsController.optionsStore.subscribeSelector(
			(o) => o.trust.allowExternalContent,
			() => this.redrawLinkedContent(),
		);
		// Accessibility > "Show accessibility status in the status bar".
		this.detachAccessibilityStatus = this.optionsController.optionsStore.subscribeSelector(
			(o) => o.accessibility.showAccessibilityStatus,
			() => this.syncAccessibilityStatus(),
		);
		this.syncAccessibilityStatus();
		// Trust Center > "Download fonts" applies to the open deck at once: off
		// removes the managed webfont `<link>`, on adds it back.
		this.detachFontDownloads = this.optionsController.optionsStore.subscribeSelector(
			(o) => o.trust.allowFontDownloads,
			() => {
				const state = this.store.get();
				this.syncWebfonts(state.slides, state.embeddedFonts);
			},
		);
		// File > Options > Save > "Automatically delete files older than N days":
		// a one-time sweep on mount is enough since new snapshots only ever land
		// with a fresh timestamp; no periodic timer is needed to keep it honest.
		void this.pruneExpiredCache();
		this.renderer.renderAll();
		this.setupAiChat();

		// The deck the host mounted with: a room that already has slides
		// outranks it (late-joiner bootstrap), unlike one opened later.
		const initialLoad =
			options.source === undefined ? null : this.loading.load(options.source, 'bootstrap');
		this.connectAudienceRole(initialLoad);
	}

	/**
	 * Mount the optional AI assistant (toggle button + lazy chat panel) when the
	 * host supplied an {@link PptxViewerOptions.ai} config. Re-callable: tears down
	 * a prior mount first, so it can re-attach after a locale-driven chrome
	 * remount. No-op (and never touches the `ai` SDK) when `ai` is absent.
	 */
	/**
	 * The CSS2 base the webfont fallback requests, or `null` when font
	 * downloads are off: the host `googleFonts` option when set, otherwise
	 * Trust Center > "Download fonts" (read live, so a load and a later
	 * toggle both see the current value).
	 */
	private googleFontsBase(): string | null {
		return resolveFontDownloadBase(
			this.options.googleFonts,
			this.optionsController?.getOptions() ?? DEFAULT_VIEWER_OPTIONS,
		);
	}

	/**
	 * Resolve the managed webfont `<link>` (removed when downloads are off)
	 * and the glyph outlines for a deck. Each run is tagged, so a superseded
	 * run's late result never applies.
	 */
	/** Resolve the open deck's webfonts again (after the host `googleFonts` policy changed). */
	protected refreshWebfonts(): void {
		const state = this.store.get();
		this.syncWebfonts(state.slides, state.embeddedFonts);
	}

	/** Whether the collaboration session (its role or readiness) currently blocks editing. */
	protected isCollaborationReadOnly(): boolean {
		return this.sessions?.isCollaborationReadOnly() ?? false;
	}

	private syncWebfonts(
		slides: readonly PptxSlide[],
		embeddedFonts: readonly PptxEmbeddedFont[],
	): void {
		const token = ++this.webfontsToken;
		void resolveGoogleWebfontHref(slides, embeddedFonts, undefined, this.googleFontsBase()).then(
			(href) => {
				if (token !== this.webfontsToken) {
					return null;
				}
				syncGoogleWebfontsLink(this.doc, href);
				return href;
			},
		);
		this.syncGlyphOutlineWebfonts(slides, embeddedFonts, token);
	}

	/**
	 * Best-effort glyph-outline bytes for catalogue webfonts. A WordArt
	 * envelope glyph (inflate/deflate/can) in a referenced (not embedded)
	 * family only gets true outline warping once the ACTUAL font file's bytes
	 * are fetched (the `<link>` stylesheet `syncGoogleWebfontsLink` injects
	 * carries no glyph geometry, see `text-warp-outline-webfont-fetch.ts`).
	 * Additive and best-effort: a failure just leaves the affine-transform
	 * fallback in place. Bumps `outlineFontsTick` (see `state-sync.ts`) so a
	 * repaint picks up newly-available outlines from `glyphOutlineFontCache`.
	 *
	 * @param token - The same `webfontsToken` value the caller's `<link>`
	 *   resolution is tagged with, so a superseded deck's late result never
	 *   applies here either.
	 */
	private syncGlyphOutlineWebfonts(
		slides: readonly PptxSlide[],
		embeddedFonts: readonly PptxEmbeddedFont[],
		token: number,
	): void {
		void loadDeckWebfontOutlines({
			slides,
			embeddedFonts,
			googleFontsBase: this.googleFontsBase(),
			cache: glyphOutlineFontCache,
			isCancelled: () => token !== this.webfontsToken,
		}).then((registered) => {
			if (registered && token === this.webfontsToken) {
				this.store.set({ outlineFontsTick: this.store.get().outlineFontsTick + 1 });
			}
			return undefined;
		});
	}

	/**
	 * Mount the canvas right-click menu against the current chrome. Re-callable:
	 * the chrome (and with it `chrome.viewport`, which owns the `contextmenu`
	 * listener) is rebuilt on every locale switch, so the menu must be re-bound
	 * to the new viewport or right-clicking stops opening anything.
	 */
	private setupContextMenu(): void {
		this.contextMenu?.destroy();
		this.contextMenu = mountElementContextMenu({
			doc: this.doc,
			store: this.store,
			getTranslator: () => this.t,
			viewport: this.lifecycle.chrome.viewport,
			getStageRoot: () =>
				this.lifecycle.chrome.stageWrap.querySelector<HTMLElement>('.pptxv-stage'),
			getEditActions: () => this.editor.getEditActions(),
			selectElement: (id) => this.editor.selectElements([id]),
			openComments: () => this.parityWorkflows.openComments(),
			openHyperlink: () => this.parityWorkflows.openHyperlink(),
			getAi: () => this.aiFocus,
			getCustomization: () => this.customization.getResolved(),
			startEditPoints: (id) => this.editor.startEditPoints(id),
		});
		this.canvasContextMenu?.destroy();
		this.canvasContextMenu = mountCanvasContextMenu({
			doc: this.doc,
			store: this.store,
			getTranslator: () => this.t,
			viewport: this.lifecycle.chrome.viewport,
			getStageRoot: () =>
				this.lifecycle.chrome.stageWrap.querySelector<HTMLElement>('.pptxv-stage'),
			getEditActions: () => this.editor.getEditActions(),
			getCustomization: () => this.customization.getResolved(),
		});
	}

	private setupAiChat(): void {
		// A handle from `pptx-vanilla-viewer/ai` brings its config and panel loader; any other
		// value is a plain config for the viewer's own lazy panel, as before.
		const assistant = aiAssistants.resolve(this.options.ai);
		this.aiChat?.destroy();
		if (!this.options.ai || !assistant || !this.customization.isAiEnabled()) {
			this.aiChat = null;
			this.aiFocus = null;
			return;
		}
		const controller = createAiFocusController({
			store: this.store,
			requestOpen: () => this.aiChat?.open(),
		});
		// Published so the canvas context menu can offer "Ask AI" / "Fix with AI"
		// as two of its own entries instead of opening a second, AI-only menu.
		this.aiFocus = controller;
		this.aiChat = mountAiChat({
			doc: this.doc,
			chrome: this.lifecycle.chrome,
			t: this.t,
			bridge: this.getOwnAiBridge(),
			config: assistant.config,
			loadPanel: assistant.panel,
			store: this.store,
			controller,
			goToSlide: (index) => this.controls.goToSlide(index),
		});
	}

	/** The viewer's one AI bridge: the assistant's, and behind a gate the host's. */
	private getOwnAiBridge(): PptxAiBridge {
		this.aiBridge ??= createVanillaAiBridge({
			store: this.store,
			editor: this.editor,
			goToSlide: (index) => this.controls.goToSlide(index),
			ensureEditable: () => {
				if (!this.store.get().editable) {
					this.setEditable(true);
				}
			},
			getHandler: () => this.loading.getHandler(),
			applyThemeUpdates: (updates) => this.editor.getEditActions().applyThemeUpdates(updates),
			getFocusedTargets: () => this.aiFocus?.getEffectiveTargets() ?? [],
			onCorePropertiesChanged: (properties) => this.options.onPropertiesChange?.(properties),
		});
		return this.aiBridge;
	}

	/** Load a host file, or attach the original backing package to an active package-backed room. */
	async loadFile(
		file: Blob | ArrayBuffer | Uint8Array,
		options?: { skipProtectedView?: boolean },
	): Promise<void> {
		await this.loadHostFile(file, options);
	}

	private async loadHostFile(
		source: PptxViewerSource,
		options?: { skipProtectedView?: boolean },
	): Promise<void> {
		if (this.sessions.getPackageBackingSession().active) {
			await this.loading.load(source, 'bootstrap', options);
			return;
		}
		// No document of the user's: what the host shows is the file of its storage.
		this.closeDocument(() => this.cloudDocument.hostContent(null));
		await this.loadDocument(source, { ...options, hostSource: true });
	}

	private async loadLocalDocument(source: PptxViewerSource, options?: LoadOptions): Promise<void> {
		this.closeDocument(this.cloudDocument.clear);
		await this.loadDocument(source, options);
	}

	/** The load path itself; a recovery or version restore of the SAME document keeps its origin. */
	private async loadDocument(file: PptxViewerSource, options?: LoadOptions): Promise<void> {
		this.replacement.loadStarted();
		this.signatureWarningAcknowledged = false;
		this.lifecycle.chrome.root.querySelector('.pptxv-version-history')?.remove();
		await this.loading.load(file, 'user', options);
	}

	/**
	 * File > Open > a cloud place: load the bytes like any open, then save, recover and gate
	 * editing through the file's own storage and edit right.
	 */
	async openCloudFile(file: CloudOpenedFile): Promise<void> {
		this.cloudDocument.open(file);
		this.applyCloudDocument();
		await this.loadDocument(file.bytes);
	}

	/** File > New, Open, Recent and the cloud places: whether to ask, and what still applies. */
	private readonly replacement = createDeckReplacement({
		live: this.live,
		isDirty: () => this.store.get().dirty,
		saves: this.saveProgress,
		dialog: () => ({ t: this.t, host: this.lifecycle?.chrome.root }),
		onError: (message, error) => this.options.onError?.(message, error),
		stored: {
			load: (bytes) => this.loadDocument(bytes),
			slide: () => this.getActiveSlideIndex(),
			goTo: (index) => this.goToSlide(index),
			isShared: () =>
				Boolean(this.options.collaboration) || this.getCollaborationStatus() !== 'disconnected',
			documents: {
				identity: () => this.cloudDocument.identity(),
				track: (serialize) => this.cloudDocument.track(serialize),
				savedAs: (fileName) => this.documentSavedAs(fileName),
			},
		},
	});

	/** The open file has this name now. */
	private documentSavedAs(fileName: string): void {
		const before = this.cloudDocument.getSnapshot().file;
		this.cloudDocument.savedAs(fileName);
		if (this.cloudDocument.getSnapshot().file !== before) this.applyCloudDocument();
	}

	/** A cloud place picked on the File page: asks first, which {@link openCloudFile} never does. */
	private async openPickedCloudFile(file: CloudOpenedFile): Promise<void> {
		await this.replacement.open({
			read: () => file,
			load: () => this.openCloudFile(file),
		});
	}

	/** Another document replaces the cloud file: the host's storage, name and edit right return. */
	private closeDocument(close: () => void): void {
		const before = this.cloudDocument.getSnapshot();
		close();
		if (this.cloudDocument.getSnapshot() !== before) this.applyCloudDocument();
	}

	/** A Save As gave a new presentation its file: the title bar shows that name. */
	private showSavedName(): void {
		if (this.cloudDocument.getSnapshot().created?.savedName !== undefined) {
			this.applyCloudDocument();
		}
	}

	/** Push the document's name and edit right to the chrome after a cloud open or clear. */
	private applyCloudDocument(): void {
		const fileName = this.getFileName();
		this.lifecycle?.chrome.titleBar?.setFileName(fileName);
		this.lifecycle?.chrome.ribbon?.setFileName(fileName);
		this.applyEditable(this.effectiveEditable());
	}

	/** The host's own name and recovery key, whatever document is open now. */
	private hostDocumentName(): { fileName: string | undefined; filePath: string | undefined } {
		return {
			fileName: this.hostFileName,
			filePath: this.options.filePath ?? this.options.autosaveFilePath,
		};
	}

	/** The storage, edit right, name and recovery key of the open document (host's or cloud file's). */
	private documentView(): CloudDocumentView {
		const view = this.openDocument();
		// Saves through it report their steps (upload, merge) to the status bar.
		return view.storage ? { ...view, storage: this.saveProgress.wrap(view.storage) } : view;
	}

	/** The same with the storage as the host or the cloud place gave it: what live changes follow. */
	private openDocument(): CloudDocumentView {
		const { file, created } = this.cloudDocument.getSnapshot();
		return resolveCloudDocumentView(
			file,
			{ storage: this.options.storage, canEdit: true, ...this.hostDocumentName() },
			created,
		);
	}

	/** The open document's name, for the title bar (chrome rebuilds read it again). */
	getFileName(): string | undefined {
		return this.documentView().fileName;
	}

	/** The current UI locale, for the chrome (a `setLocale` rebuilds it). */
	getLocale(): string {
		return this.currentLocale;
	}

	/** The host's `fileProviders` as File > Open places (empty: the Open page has none). */
	getCloudFiles(): BackstageCloudFiles {
		return {
			providers: this.options.fileProviders ?? [],
			locale: this.currentLocale,
			open: (file) => void this.openPickedCloudFile(file),
		};
	}

	/**
	 * File > Open. When the host supplied `onOpenFile` it is invoked instead of the
	 * built-in picker, and the host loads the chosen deck itself (`loadFile`).
	 */
	openFile(): void {
		if (this.options.onOpenFile) {
			this.options.onOpenFile();
			return;
		}
		void this.replacement.openDevice((buffer) => this.loadLocalDocument(buffer));
	}

	openRecentFile(key: string): void {
		void this.replacement.openRecent(key, this.options.storage, (bytes) =>
			this.loadLocalDocument(bytes),
		);
	}

	/** File > New. The host's `onNewFile`, when it has one, is invoked instead. */
	createPresentation(templateId: string): void {
		if (this.options.onNewFile) {
			this.options.onNewFile(templateId);
			return;
		}
		if (this.getCollaborationState().active) {
			this.store.set({
				compatToasts: [
					NEW_WHILE_SHARED_TOAST,
					...this.store
						.get()
						.compatToasts.filter((toast) => toast.id !== NEW_WHILE_SHARED_TOAST.id),
				],
			});
			return;
		}
		// The new presentation opens like a file while a deck loads or after its load failed (there
		// is no package whose slides could be swapped), in Protected View, and when the open document
		// has a file or name to save to, which Undo could not give back.
		const startNew = () => {
			this.cloudDocument.startNew(this.hostDocumentName());
			this.applyCloudDocument();
		};
		void this.replacement.create({
			templateId,
			opensAsFile: () => {
				const { deckLoading, protectedView } = this.store.get();
				return deckLoading || protectedView || hasNamedSaveTarget(this.documentView());
			},
			undoable: true,
			swap: () => {
				// The last edits go to the old document's recovery copy, then its file, name and key
				// are let go, so no later Save or autosave reaches them.
				this.sessions.releaseAutosaveDocument();
				const before = this.cloudDocument.getSnapshot();
				startNew();
				if (!this.store.get().editable) {
					// The slides cannot change here, so the open document stays what it was.
					if (before.file) this.cloudDocument.open(before.file);
					else if (!before.created) this.cloudDocument.clear();
					this.applyCloudDocument();
					return;
				}
				// The load first: what is still typed belongs to the presentation that goes.
				this.store.set({ deckLoad: this.store.get().deckLoad + 1 });
				this.editor.commitSlides(createBackstagePresentation(templateId), 0);
			},
			load: (bytes) => {
				this.sessions.releaseAutosaveDocument(true);
				startNew();
				return this.loadDocument(bytes, { skipProtectedView: true });
			},
		});
	}

	async loadUrl(url: string): Promise<void> {
		await this.loadHostFile(url);
	}

	next = (): void => {
		this.controls.next();
	};
	/** The timed advance of a running show (see `presentation-auto-advance.ts`). */
	advanceShow = (): ShowSlideArrival | undefined => this.controls.next();
	prev = (): void => this.controls.prev();
	goToSlide = (index: number): void => this.controls.goToSlide(index);
	/** PowerPoint's Hide Slide: toggle the active slide's skip-in-show flag. */
	toggleHideCurrentSlide = (): void => this.toggleHideSlides([this.store.get().currentSlide]);
	/** Home: the show's first slide (skips a hidden slide 1 while presenting). */
	goToFirstSlide = (): void => this.controls.firstSlide();
	/** End: the show's last slide (skips trailing hidden slides while presenting). */
	goToLastSlide = (): void => this.controls.lastSlide();
	/** "Present From Beginning"'s target deck index (skips a hidden slide 1 / honours the authored range). */
	firstShowSlideIndex = (): number => this.controls.firstShowSlideIndex();
	getSlideCount = (): number => this.controls.slideCount();
	getCurrentSlide = (): number => this.controls.currentSlide();
	getZoom = (): number => this.controls.zoom();

	setZoom(zoom: number): void {
		this.controls.setZoom(zoom);
	}

	zoomIn = (): void => this.controls.zoomIn();
	zoomOut = (): void => this.controls.zoomOut();
	zoomToFit = (): void => this.controls.zoomToFit();
	zoomReset = (): void => this.controls.setZoom(1);
	goTo = (index: number): void => this.goToSlide(index);
	goPrev = (): void => this.prev();
	goNext = (): void => this.next();
	getContent = (): Promise<Uint8Array> => this.save();
	getMode = (): ViewerMode => {
		const state = this.store.get();
		return state.masterViewTarget
			? 'master'
			: state.presenting
				? 'present'
				: state.editable
					? 'edit'
					: 'preview';
	};
	setMode = (mode: ViewerMode): void => {
		if (mode === 'present') {
			void this.enterPresentation();
			return;
		}
		if (this.store.get().presenting) {
			void this.exitPresentation();
		}
		this.setEditable(mode === 'edit' || mode === 'master');
		if (mode === 'master' && !this.store.get().masterViewTarget) {
			this.toggleMasterNavigation();
		}
		if (mode !== 'master' && this.store.get().masterViewTarget) {
			this.toggleMasterNavigation(this.store.get().masterViewTab);
		}
	};
	getActiveSlideIndex = (): number => this.getCurrentSlide();
	setActiveSlideIndex = (index: number): void => this.goToSlide(index);
	isDirty = (): boolean => this.store.get().dirty;
	/** The revision of the document as it is now; changes after every edit. */
	getSaveRevision = (): number => this.editor.getSaveRevision();
	/** Serialise for a host that persists the deck itself; the document stays dirty. */
	getSaveSnapshot = (): Promise<PptxSaveSnapshot> => this.editor.getSaveSnapshot();
	/** The host persisted `revision`: the document is clean only if it is still current. */
	acknowledgeSave = (revision: number): PptxSaveAcknowledgement =>
		this.editor.acknowledgeSave(revision);
	getSlides = (): readonly PptxSlide[] => this.hostSlides.slides(this.store.get().slides);
	getSlide = (index: number): PptxSlide | undefined =>
		this.hostSlides.slide(this.store.get().slides[index]);
	getActiveSlide = (): PptxSlide | undefined => this.getSlide(this.getCurrentSlide());
	getElements = (index = this.getCurrentSlide()): readonly PptxElement[] =>
		this.getSlide(index)?.elements ?? [];
	// A group member too (selected by clicking into its group), in slide space
	// like the editor shows it.
	getElementById = (id: string, index = this.getCurrentSlide()): PptxElement | undefined =>
		slideSpaceElement(this.getElements(index), id) ?? undefined;
	updateElements = async (
		updates: readonly ElementUpdate[],
		options?: ElementUpdateOptions,
	): Promise<void> => {
		commitElementUpdateBatch(updates, options, {
			getTarget: () => {
				const state = this.store.get();
				return {
					canEdit: this.canMutate(),
					mode: this.getMode(),
					loaded: !state.loading && !state.error,
					editTemplateMode: state.editTemplateMode,
				};
			},
			getSlides: () => this.store.get().slides,
			hasActivePointerInteraction: () => this.editor.hasActivePointerInteraction(),
			commitPendingText: () =>
				this.container.querySelector<HTMLElement>('[data-inline-editor]')?.blur(),
			commitSlides: (next, label) => this.editor.commitElementUpdates(next, label),
		});
	};
	/** The effective edit right: host, cloud file, Protected View and a read-only lock together. */
	private canMutate(): boolean {
		const state = this.store.get();
		return state.editable && !state.protectedView && !isReadOnlyLocked(state);
	}
	private readonly drawingControls = createDrawingControls({
		canEdit: () => this.canMutate(),
		getTool: () => this.store.get().drawTool,
		setTool: (tool) => this.editor.setDrawTool(tool),
		setColor: (color) => this.editor.setDrawColor(color),
		setWidth: (width) => this.editor.setDrawWidth(width),
	});
	getActiveTool = this.drawingControls.getActiveTool;
	setActiveTool = this.drawingControls.setActiveTool;
	setDrawingColor = this.drawingControls.setDrawingColor;
	setDrawingWidth = this.drawingControls.setDrawingWidth;
	/** The bridge the built-in assistant uses, for a host's own assistant; needs no `ai` option. */
	getAiBridge = (): PptxAiBridge =>
		(this.hostAiBridge ??= gateHostAiBridge(
			this.getOwnAiBridge(),
			() => this.canMutate(),
			this.hostSlides,
		));
	updateElement = (id: string, updates: Partial<PptxElement>): void => {
		if (this.canMutate()) {
			this.editor.applyElementPatch(id, updates);
		}
	};
	addElement = (element: PptxElement): string | undefined => {
		const state = this.store.get();
		const prepared = prepareElementForInsertion(element, {
			canEdit: this.canMutate(),
			mode: this.getMode(),
			hasActiveSlide:
				!state.loading &&
				!state.error &&
				Boolean(state.slides[state.currentSlide]) &&
				!isPendingSlide(state.slides[state.currentSlide]),
			editTemplateMode: state.editTemplateMode,
		});
		if (!prepared) {
			return undefined;
		}
		this.container.querySelector<HTMLElement>('[data-inline-editor]')?.blur();
		this.editor.getEditActions().insertElement(prepared);
		return prepared.id;
	};
	deleteElements = (ids: string[]): void => {
		if (!this.canMutate()) {
			return;
		}
		this.editor.selectElements(ids);
		this.editor.deleteSelected();
	};
	duplicateElement = (id: string): string | undefined => {
		if (!this.canMutate()) {
			return undefined;
		}
		this.editor.selectElements([id]);
		return this.editor.duplicateSelected() ?? undefined;
	};
	getSelectedElementIds = (): string[] => [...this.store.get().selectedElementIds];
	selectElements = (ids: string[]): void => this.editor.selectElements(ids);
	clearSelection = (): void => this.editor.selectElements([]);
	addSlide = (afterIndex = this.store.get().slides.length - 1): void => {
		// Refused read-only, except the first slide of an empty deck (host-side deck creation).
		if (!this.canMutate() && this.store.get().slides.length > 0) {
			return;
		}
		const next = [...this.store.get().slides];
		const index = Math.min(Math.max(afterIndex + 1, 0), next.length);
		next.splice(index, 0, createBlankSlide(index + 1, makeSlideId));
		this.editor.commitSlides(this.renumber(next), index);
	};
	deleteSlides = (indexes: number[]): void => {
		if (!this.canMutate()) {
			return;
		}
		const remove = new Set(indexes);
		const next = this.store.get().slides.filter((_, index) => !remove.has(index));
		if (next.length > 0) {
			this.editor.commitSlides(this.renumber(next));
		}
	};
	pasteSlides = (request: SlidePasteRequest): void => {
		if (!request.copies.length || !this.store.get().editable) {
			return;
		}
		const state = this.store.get();
		const next = insertSlidePaste(state.slides, request);
		this.editor.commitSlides(next, request.insertAt);
		if (!pendingSlidesIntact(next)) {
			return;
		}
		this.store.set({
			templateElementsBySlideId: applySlidePasteTemplates(state.templateElementsBySlideId, request),
		});
	};
	duplicateSlides = (indexes: number[]): void => {
		if (!this.canMutate()) {
			return;
		}
		const selected = new Set(indexes);
		const next = this.store
			.get()
			.slides.flatMap((slide, index) =>
				selected.has(index)
					? [slide, { ...duplicateSlide(slide, index + 1), id: makeSlideId() }]
					: [slide],
			);
		this.editor.commitSlides(this.renumber(next));
	};
	moveSlide = (fromIndex: number, toIndex: number): void => {
		if (!this.canMutate()) {
			return;
		}
		const slides = this.store.get().slides;
		const next = [...slides];
		if (!next[fromIndex] || toIndex < 0 || toIndex >= next.length || fromIndex === toIndex) {
			return;
		}
		const [slide] = next.splice(fromIndex, 1);
		next.splice(toIndex, 0, slide);
		this.editor.commitSlides(this.renumber(remapZoomTargets(slides, next)), toIndex);
	};
	toggleHideSlides = (indexes: number[]): void => {
		if (!this.canMutate()) {
			return;
		}
		const selected = new Set(indexes);
		this.editor.commitSlides(
			this.store
				.get()
				.slides.map((slide, index) =>
					selected.has(index) ? { ...slide, hidden: !slide.hidden } : slide,
				),
		);
	};
	private renumber(slides: PptxSlide[]): PptxSlide[] {
		return slides.map((slide, index) => ({ ...slide, slideNumber: index + 1 }));
	}

	/** Expand/collapse the speaker-notes panel; persists for the instance's life. */
	toggleNotes(): void {
		this.store.set({ notesExpanded: !this.store.get().notesExpanded });
	}

	/**
	 * Apply a viewer chrome theme (pass `undefined` to reset to defaults).
	 * When `theme` matches a catalog entry's `theme` by reference (the shared
	 * `THEME_CATALOG` presets, or a host's own `availableThemes`), the match
	 * also updates `currentThemeKey` and persists the choice: to
	 * `options.onThemeChange` when the host supplied one, otherwise to
	 * `localStorage` via `writeStoredViewerPrefs`. A theme with no catalog
	 * match (an ad hoc `ViewerTheme` a host passes directly) still applies but
	 * isn't tracked as a "choice", matching how the Design tab's own gallery
	 * already calls this method.
	 */
	setTheme(theme: ViewerTheme | undefined): void {
		this.lifecycle.appliedThemeVars = applyThemeVars(
			this.lifecycle.chrome.root,
			theme,
			this.lifecycle.appliedThemeVars,
		);
		this.currentTheme = theme;
		const key = findThemeCatalogKey(theme, this.availableThemes);
		if (key === undefined) {
			return;
		}
		this.currentThemeKey = key;
		if (this.options.onThemeChange) {
			this.options.onThemeChange(key);
		} else {
			writeStoredViewerPrefs({ themeKey: key });
		}
	}

	/**
	 * Replace the host's fonts (the `fonts` option) on the mounted viewer: faces no longer listed
	 * are removed, new ones registered, and text measured again. An equal list changes nothing.
	 * Resolves once the faces are registered; never rejects.
	 */
	setFonts(fonts: readonly HostFont[] | null | undefined): Promise<void> {
		return this.hostFonts ? this.hostFonts.update(fonts).then(() => undefined) : Promise.resolve();
	}

	applyPresentationTheme(presetId: string): void {
		void applyPresentationThemePreset({
			presetId,
			loading: this.loading,
			store: this.store,
			editor: this.editor,
		});
	}

	private syncAccessibilityStatus(): void {
		this.lifecycle.chrome.statusBar?.setAccessibilitySlides(
			slidesToCheck(
				this.store.get().slides,
				this.optionsController.getOptions(),
				isPanelVisible(this.customization.getResolved(), 'accessibilityPane'),
			),
		);
	}

	/** Run the shared WCAG checks against the live deck and show the results. */
	openAccessibility(): void {
		if (!isPanelVisible(this.customization.getResolved(), 'accessibilityPane')) {
			return;
		}
		this.lifecycle.chrome.accessibility.open(collectAccessibilityIssues(this.store.get().slides));
	}

	openSettings(tab: 'general' | 'shortcuts' = 'general'): void {
		// No-op when the host removed File > Options (every entry point routes here).
		if (this.customization.isDialogAvailable('options')) {
			this.parityWorkflows.openSettings(tab);
		}
	}

	openSetUpSlideShow(): void {
		this.parityWorkflows.openSetUpSlideShow();
	}

	toggleSubtitles(): void {
		// The file does not hold this setting, so it is no edit to undo or save.
		const { presentationProperties } = this.store.get();
		this.store.set({
			presentationProperties: toggleCaptions(
				presentationProperties,
				this.getResolvedCustomization(),
			),
		});
	}

	subtitleOptionsStore() {
		return this.optionsController?.optionsStore;
	}

	openHeaderFooter(): void {
		this.parityWorkflows.openHeaderFooter();
	}

	openCompare(): void {
		this.parityWorkflows.openCompare();
	}

	openPrintDialog(): void {
		if (this.customization.isDialogAvailable('print')) {
			this.exporter.preparePrint();
			this.parityWorkflows.openPrintDialog();
		}
	}

	private canNarrate(): boolean {
		return this.canMutate() && isFeatureEnabled(this.getResolvedCustomization(), 'recordNarration');
	}

	/** Record > From Beginning and From Current Slide. */
	recordShow(from: NarrationStart): void {
		if (this.canNarrate()) {
			this.narration.start(from);
		} else {
			this.startRehearsal();
		}
	}

	startRehearsal(): void {
		this.parityWorkflows.startRehearsal();
	}

	openSelectionPane(): void {
		this.parityWorkflows.openSelectionPane();
	}

	openSlideSorter(): void {
		this.parityWorkflows.openSlideSorter();
	}

	/**
	 * PowerPoint's Reading View: the deck at full window size with the chrome
	 * reduced to a nav bar. Not a slide show, so no Fullscreen API is involved.
	 */
	openReadingView(): void {
		this.parityWorkflows.openReadingView();
	}

	/**
	 * PowerPoint's Outline view: the deck as an editable indented text document.
	 * Edits route through the normal whole-deck commit, so they undo like any
	 * other structural change.
	 */
	openOutlineView(): void {
		this.parityWorkflows.openOutlineView();
	}

	/** View > Notes Page: one slide above its editable notes at a time. */
	openNotesPage(): void {
		this.parityWorkflows.openNotesPage();
	}

	openComments(toggle = false): void {
		this.parityWorkflows.openComments(toggle);
	}

	openHyperlink(): void {
		this.parityWorkflows.openHyperlink();
	}

	openCustomShows(): void {
		this.parityWorkflows.openCustomShows();
	}

	/** Open the document metadata editor backed by the current loaded deck. */
	openDocumentProperties(): void {
		const state = this.store.get();
		openDocumentPropertiesDialog(this.doc, this.t, {
			slides: state.slides,
			core: state.coreProperties,
			app: state.appProperties,
			custom: state.customProperties,
			editable: state.editable,
			onSave: (core, app, custom) => {
				this.editor.updateDocumentProperties(core, app, custom);
				if (state.editable) {
					this.options.onPropertiesChange?.(core);
				}
			},
			owner: this.getDialogRegions(),
		});
	}

	openFontEmbedding(): void {
		const state = this.store.get();
		// The toggle lives in the store, not on this instance: the save path reads
		// it there and passes it to the shared `embeddedFontSaveOptions`, so
		// turning it off genuinely strips the deck's embedded font data.
		const descriptor = describeFontEmbedding(state.embeddedFonts.map((font) => font.name));
		openFontEmbeddingDialog(this.doc, this.t, {
			slides: state.slides,
			embeddedFonts: state.embeddedFonts,
			enabled: state.embedFonts,
			canEmbed: descriptor.interactive,
			unavailableKey: descriptor.disabledReasonKey,
			onToggle: (enabled) => this.store.set({ embedFonts: enabled }),
			owner: this.getDialogRegions(),
		});
	}

	openDigitalSignatures(): void {
		if (!this.customization.isDialogAvailable('signatures')) {
			return;
		}
		openDigitalSignaturesDialog(
			this.doc,
			this.t,
			signatureStatusView(this.store.get().signatures, this.currentLocale),
			this.getDialogRegions(),
		);
	}

	openPasswordProtection(): void {
		if (!this.customization.isDialogAvailable('passwordProtection')) {
			return;
		}
		openPasswordProtectionDialog(this.doc, this.t, {
			protected: this.store.get().isPasswordProtected,
			// The secret is kept, not just the badge: the save path reads it and
			// serialises through `saveEncrypted` (shared `planDeckSave`).
			onSet: (password) => {
				this.store.set({ isPasswordProtected: true, presentationPassword: password });
			},
			onRemove: () => {
				this.store.set({ isPasswordProtected: false, presentationPassword: null });
			},
			owner: this.getDialogRegions(),
		});
	}

	openVersionHistory(): void {
		openVersionHistoryPanel(this.doc, this.lifecycle.chrome.root, this.t, {
			filePath: this.autosaveFilePath(),
			storage: this.documentView().storage,
			// A prior local AutoRecover snapshot of the SAME document, not a new
			// file being opened, so Protected View does not apply.
			onRestore: (bytes) =>
				void this.replacement.restoreVersion(bytes, () =>
					this.loadDocument(bytes, { skipProtectedView: true }),
				),
		});
	}

	/**
	 * Mount the presenter console on this screen.
	 *
	 * Deliberately does NOT open the audience display. Vanilla used to do both
	 * at once, which is why its `audience` control always read "Close Audience
	 * Window" the moment the console appeared while the other four read "Open".
	 * In every other binding presenter view is the presenter's own surface and
	 * the audience window is a separate, explicit toggle; coupling them also
	 * meant a presenter who only wanted their notes got a popup they had to
	 * dismiss.
	 */
	openPresenterView(): void {
		this.store.set({ notesExpanded: true });
		this.presenterView?.dispose();
		// The single-column phone console on a phone, the split-screen one otherwise.
		this.presenterView = mountResponsivePresenterView(this.buildPresenterViewOptions());
		this.markPresenterConsoleOpen(true);
		this.showCaptions?.sync();
		this.renderLocalPresenterEffects();
		this.annotations.sync(this.presenterSnapshot);

		// The presenter's own screen must be IN the show, not an editor with a
		// console laid over it: without this `presenting` stayed false, so the
		// slide stayed editable and neither click-to-advance nor the presentation
		// keymap reached it.
		if (!this.store.get().presenting) {
			void this.enterPresentation();
			return;
		}
		// The control of the show that opened it goes away; the keys need the focus in the viewer.
		this.lifecycle.chrome.root.focus();
	}

	/**
	 * Open the audience display in its own window and hand it the deck.
	 *
	 * Split out of {@link openPresenterView} so the console and the second
	 * screen are independent, as they are in the other four bindings.
	 */
	openAudienceWindow(): void {
		this.closeAudienceWindow();
		// Arm the latch BEFORE the popup exists. Opening it drops this window out
		// of fullscreen, and the `fullscreenchange` that says so is dispatched on
		// a later task: by the time it arrives, nothing in the DOM distinguishes
		// it from the presenter pressing Escape. Only intent does, and this is
		// where the intent is known. Arm it only when a show is actually running;
		// arming from the editor would leave the latch to swallow the presenter's
		// first real Escape a moment later.
		if (this.store.get().presenting) {
			this.presenterShowGuard.expectAudienceBounce();
		}
		if (!this.presenterSession.openAudience()) {
			// A blocked popup causes no bounce, so a latch left armed here would
			// eat the presenter's next Escape.
			this.presenterShowGuard.disarm();
			return;
		}
		this.presenterView?.syncSnapshot();
	}

	private isAudienceWindowOpen(): boolean {
		return this.presenterSession.getSnapshot().audienceOpen;
	}

	/** Current presenter snapshot (pointer tool, blackout, ink, captions). */
	getPresenterSnapshot(): PresentationSnapshot {
		return this.presenterSnapshot;
	}

	updatePresenterSnapshot(patch: Partial<PresentationSnapshot>): void {
		this.presenterSession.updateSnapshot(patch);
		this.renderLocalPresenterEffects();
		this.annotations.sync(this.presenterSnapshot);
		this.syncPresentationToolbar();
		// The console reads the snapshot for its pressed states and its zoom, and
		// it holds no copy of its own: every mutation, wherever it came from,
		// lands here and repaints it.
		this.presenterView?.syncSnapshot();
	}

	/**
	 * The presenter's effects on this audience display: the blank screen and the
	 * captions on the chrome root (so they stay visible in fullscreen), the ink
	 * and the laser in the stage wrap, the box the slide is drawn in, since the
	 * snapshot holds fractions of the slide and the display may be letterboxed.
	 */
	private renderAudienceMirror(snapshot: PresentationSnapshot): void {
		const chrome = this.lifecycle.chrome;
		renderAudienceEffects(chrome.root, snapshot, undefined, chrome.stageWrap);
	}

	private renderLocalPresenterEffects(): void {
		if (this.presenterSession.getSnapshot().role === 'audience') {
			return;
		}
		const root = this.lifecycle.chrome.root;
		renderAudienceEffects(
			root,
			this.store.get().presenting
				? this.presenterSnapshot
				: { ...this.presenterSnapshot, blackout: 'none', subtitlesVisible: false },
			{
				slideArea: this.presenterView?.annotationStage ?? root,
				listening: this.t('pptx.subtitles.listening'),
			},
		);
	}

	/**
	 * Assemble the presenter console's dependencies.
	 *
	 * All of it is read through getters rather than captured: the console
	 * outlives individual slides, snapshots and even chrome remounts, and a
	 * captured slide array is how a console ends up painting a stale deck after
	 * an edit.
	 */
	private buildPresenterViewOptions(): ResponsivePresenterViewOptions {
		return {
			doc: this.doc,
			t: this.t,
			// The CHROME ROOT, not the host container. The chrome root is the
			// element the Fullscreen API is holding, and a fullscreen browser
			// paints only that element's subtree: a console mounted alongside it
			// is in the DOM, reports its own layout, and is simply never drawn.
			container: this.lifecycle.chrome.root,
			getSnapshot: () => this.presenterSnapshot,
			getCustomization: () => this.getResolvedCustomization(),
			getSlides: () => this.store.get().slides,
			getCurrent: () => this.getCurrentSlide(),
			getElapsedMs: () => presenterElapsed(this.presenterSession.getSnapshot().timer),
			canvasSize: () => this.store.get().canvasSize,
			// Resolved on every read so a show selected (or deleted) mid session is
			// honoured; the same rule `viewer-controls`' `showOrder` uses.
			getActiveCustomShow: () => {
				const state = this.store.get();
				return state.activeCustomShowId
					? (state.customShows.find(({ id }) => id === state.activeCustomShowId) ?? null)
					: null;
			},
			getAuthoredRange: () => {
				const state = this.store.get();
				return resolveAuthoredSlideRange(state.presentationProperties, state.slides.length);
			},
			renderSlide: (slide, scale) => this.renderer.renderSlideNode(slide, scale),
			navigate: (index) => this.goToSlide(index),
			move: (direction) => (direction === 1 ? this.controls.next() : this.controls.prev()),
			isAudienceOpen: () => this.isAudienceWindowOpen(),
			toggleTimer: () => this.updatePresenterSnapshot({ paused: !this.presenterSnapshot.paused }),
			resetTimer: () => this.updatePresenterSnapshot({ paused: false, elapsedMs: 0 }),
			stepZoom: (direction) =>
				this.updatePresenterSnapshot({
					zoom: stepPresenterZoom(
						this.presenterSnapshot.zoom ?? { scale: 1, originX: 0.5, originY: 0.5 },
						direction,
					),
				}),
			resetZoom: () =>
				this.updatePresenterSnapshot({ zoom: { scale: 1, originX: 0.5, originY: 0.5 } }),
			setPointerTool: (tool) =>
				this.updatePresenterSnapshot({
					pointer: {
						...(this.presenterSnapshot.pointer ?? { x: 0.5, y: 0.5, color: '#ef4444' }),
						tool,
					},
				}),
			setBlackout: (value) =>
				this.updatePresenterSnapshot({
					blackout: this.presenterSnapshot.blackout === value ? 'none' : value,
				}),
			toggleCaptions: () => this.toggleSubtitles(),
			toggleAudience: () =>
				this.isAudienceWindowOpen() ? this.closeAudienceWindow() : this.openAudienceWindow(),
			swapDisplays: () => this.swapPresenterDisplays(),
			end: () => void this.exitPresentation(),
			updateSnapshot: (patch) => this.updatePresenterSnapshot(patch),
			// Turning the phone swapped the console: the ink layer and the blank
			// screen follow it onto the new slide box.
			onSurfaceChange: () => {
				this.renderLocalPresenterEffects();
				this.annotations.sync(this.presenterSnapshot);
				this.showCaptions?.sync();
			},
		};
	}

	/**
	 * Erase All Ink on Slide (E, and the show toolbar's Erase button): the slide on stage only,
	 * as in every binding. Leaving the show still offers to keep the other slides' ink.
	 */
	clearPresentationAnnotations(): void {
		this.annotations.clearSlide();
	}

	/**
	 * Reflect the presenter snapshot on the show toolbar.
	 *
	 * The snapshot is the single source of truth for the active pointer tool and
	 * the show's ink, so the bar never keeps its own copy: every mutation, from a
	 * bar button, a keyboard shortcut or the presenter console, lands here.
	 */
	/**
	 * Mark the chrome while the presenter console owns the screen.
	 *
	 * The show toolbar has to stand down: the console carries its own
	 * navigation, annotation tools and End control, and leaving the bar up put a
	 * SECOND set of them over the console, at a higher stacking order.
	 */
	private markPresenterConsoleOpen(open: boolean): void {
		this.lifecycle.chrome.root.classList.toggle('pptxv-presenter-open', open);
	}

	private syncPresentationToolbar(): void {
		this.lifecycle.chrome.presentationToolbar.update({
			tool: this.presenterSnapshot.pointer?.tool ?? 'none',
			blackout: this.presenterSnapshot.blackout,
			inkSlides: (this.presenterSnapshot.inkStrokes ?? []).map((stroke) => stroke.slideIndex),
			presenterViewActive: this.presenterView !== null,
		});
	}

	/**
	 * The show toolbar's presenter-view control: mount the presenter console
	 * when it is closed, tear it down when it is open. Closing the console also
	 * closes the audience display, because the console owns the only control
	 * that could close it afterwards.
	 */
	togglePresenterView(): void {
		if (this.presenterView) {
			this.closePresenterView();
			return;
		}
		this.openPresenterView();
		this.syncPresentationToolbar();
	}

	private closePresenterView(): void {
		if (!this.presenterView) {
			return;
		}
		this.presenterView.dispose();
		this.presenterView = null;
		this.closeAudienceWindow();
		this.markPresenterConsoleOpen(false);
		this.showCaptions?.sync();
		this.renderLocalPresenterEffects();
		this.annotations.sync(this.presenterSnapshot);
		this.syncPresentationToolbar();
	}

	/**
	 * PowerPoint's Ctrl+S during a show: raise "See All Slides".
	 *
	 * The navigator is built by the presenter console, so the console comes up
	 * with it rather than a second grid being assembled over the show. The key
	 * resolved in the shared map long before this existed and was then dropped on
	 * the floor, so the show swallowed Ctrl+S and did nothing at all.
	 */
	showPresentationAllSlides(): void {
		if (!this.presenterView) {
			this.openPresenterView();
			this.syncPresentationToolbar();
		}
		this.presenterView?.showAllSlides();
	}

	/** File > Options > Advanced > "Show menu on right mouse click". */
	shouldShowPresentationContextMenu(): boolean {
		return this.optionsController?.getOptions().advanced.slideShowShowMenuOnRightClick ?? true;
	}

	/** Whether this viewer is a presenter's audience display (`ChromeHost`). */
	isAudienceDisplay(): boolean {
		return this.presenterSession.getSnapshot().role === 'audience';
	}

	/**
	 * Trade places with the audience display, PowerPoint's "Swap displays".
	 * A no-op when no audience window is open, which is why the console's
	 * control is disabled in that state.
	 */
	private swapPresenterDisplays(): void {
		void this.presenterSession.swapDisplays();
	}

	/**
	 * Tell the fullscreen handler what a fullscreen exit during a running show
	 * meant. Delegates to the shared one-shot latch, which only answers
	 * `'restore-show'` for the bounce {@link openPresenterView} armed it for.
	 */
	classifyPresentationExit(): 'end-show' | 'restore-show' {
		return this.presenterShowGuard.classifyFullscreenExit();
	}

	/**
	 * Connect the presenter session; on an audience window, show the deck as a slide show on the
	 * presenter's slide. The deck is the host's `source` (its load is `initialLoad`) or, without
	 * one, the presenter's hand-off (`presenterSession.loadDeck`, else IndexedDB). The other
	 * bindings start an audience window in the show whoever supplied the deck; so does this one.
	 */
	private connectAudienceRole(initialLoad: Promise<unknown> | null): void {
		this.presenterSession.connect();
		const audienceSession = parsePresentationSessionId(window.location.hash);
		if (!audienceSession) {
			return;
		}
		const loaded =
			initialLoad ??
			Promise.resolve()
				.then(() => loadPresenterSessionDeck(this.options.presenterSession, audienceSession))
				.then(async (bytes) => {
					if (!bytes || this.destroyed) {
						return false;
					}
					// An audience-view handoff is a bootstrap too: nobody picked this
					// deck during the session.
					await this.loading.load(bytes, 'bootstrap');
					return true;
				});
		void loaded
			.then(async (shown) => {
				if (shown === false || this.destroyed || !this.loading.getHandler()) {
					return undefined;
				}
				this.goToSlide(this.presenterSession.getSnapshot().snapshot.slideIndex);
				await this.enterPresentation();
				return undefined;
			})
			.catch((error: unknown) => {
				if (!this.destroyed) {
					this.options.onError?.(this.t('pptx.viewer.loadError'), error);
				}
			});
	}

	private closeAudienceWindow(): void {
		this.presenterSession.closeAudience();
		// The console outlives the audience display: they are independent
		// surfaces, and repainting is only needed so the `audience` control
		// flips back to "Open Audience Window".
		this.presenterView?.syncSnapshot();
		// Deliberately does NOT disarm the latch. Closing the audience display
		// again does not un-open the popup, so a fullscreen bounce it already
		// caused can still be in flight; the latch's own time bound is what
		// stops it outliving that. This path is also reached when the deck fails
		// to hand over, and ending the presenter's show because of a failed
		// handover would be the very bug this guard exists to prevent.
	}

	/**
	 * Switch the UI locale (rebuilds the chrome labels). Persists the choice
	 * the same way {@link setTheme} does: `options.onLocaleChange` when the
	 * host supplied one, otherwise `localStorage` via `writeStoredViewerPrefs`.
	 */
	setLocale(locale: string): void {
		this.t = createTranslator(locale, this.options.messages);
		this.currentLocale = locale;
		this.rewordSignatureNotice();
		// Chrome labels are baked at build time; rebuild it under the new locale.
		this.rebuildChrome();
		if (this.options.onLocaleChange) {
			this.options.onLocaleChange(locale);
		} else {
			writeStoredViewerPrefs({ localeCode: locale });
		}
	}

	/**
	 * Show or hide the toolbar (the `showToolbar` option) on a live viewer. Only
	 * the chrome is rebuilt, as for a locale switch: the deck, the selection's
	 * slide, unsaved edits and the undo history stay as they are.
	 */
	setShowToolbar(show: boolean): void {
		if (this.customization.setShowToolbar(show)) {
			this.rebuildChrome();
		}
	}

	/** The host renamed the file (the `fileName` option); the deck and the undo history stay. */
	setFileName(fileName: string | undefined): void {
		this.hostFileName = fileName;
		this.applyCloudDocument();
	}

	setEditable(editable: boolean): void {
		this.requestedEditable = editable;
		this.applyEditable(this.effectiveEditable());
	}

	/** Makes the deck read-only (true wins over `editable`) or lifts that restriction. */
	setReadOnly(readOnly: boolean): void {
		this.requestedReadOnly = readOnly;
		this.applyEditable(this.effectiveEditable());
	}

	/**
	 * The edit state the viewer actually runs in: what the host asked for (the
	 * `editable` option and `readOnly` flag, `setEditable`), AND-ed with a
	 * collaboration read-only role, the `capabilities.edit` customisation and
	 * the deck's read-only recommendation until "Edit anyway" lifts it.
	 */
	private effectiveEditable(): boolean {
		return (
			this.requestedEditable &&
			!this.requestedReadOnly &&
			!this.sessions?.isCollaborationReadOnly() &&
			isEditingAllowed(this.customization.getResolved()) &&
			!isReadOnlyLocked(this.store.get()) &&
			// A file the cloud service leaves read-only stays read-only.
			this.documentView().canEdit
		);
	}

	private applyEditable(editable: boolean): void {
		this.store.set({ editable });
		this.editor.setEditable(editable);
	}

	/** Trust Center > Protected View's "Enable Editing" banner button. */
	enableEditingFromProtectedView(): void {
		this.store.set({ protectedView: false });
		this.setEditable(true);
	}

	/**
	 * The read-only recommendation banner's "Edit anyway" button
	 * (`p:modifyVerifier` / "Mark as Final"): lifts the lock and hides the
	 * banner, unlike plain dismiss which only hides it. The lock is ANDed into
	 * {@link effectiveEditable}, so lifting it never turns on editing the host
	 * did not ask for.
	 *
	 * When the recommendation's `requiresPassword` is set (a `modifyVerifier`
	 * with a hash this viewer can check), this opens the inline password
	 * prompt instead of unlocking immediately: PowerPoint's own "read-only
	 * recommended" prompt keeps the deck locked until the correct password is
	 * entered, and a wrong one leaves it locked.
	 */
	editAnywayFromReadOnlyRecommendation(): void {
		this.readOnlyActions.editAnyway();
		this.applyEditable(this.effectiveEditable());
	}

	/** The read-only recommendation banner's plain close button: hides the banner, keeps the lock. */
	dismissReadOnlyBanner(): void {
		this.readOnlyActions.dismiss();
	}

	/**
	 * Enable Content on the security bar: draw this presentation's linked pictures and media,
	 * in this viewer only. Nothing reloads: the deck, its unsaved state, the slide on screen,
	 * undo history, autosave and a collaboration session carry on as they were.
	 */
	enableExternalContent(): void {
		this.store.set({ externalContentEnabled: true });
	}

	/** The security bar's close button: the linked content stays blocked. */
	closeExternalContentBar(): void {
		this.store.set({ externalContentBarClosed: true });
	}

	/** Whether the security bar shows for the loaded deck. */
	externalContentBarVisible(): boolean {
		return this.externalContentViewOf(this.store.get()).barVisible;
	}

	/** Whether this viewer draws the deck's linked web content now. */
	linkedContentAllowed(): boolean {
		return this.externalContentViewOf(this.store.get()).allowed;
	}

	private externalContentViewOf(state: ViewerState): ExternalContentView {
		return externalContentView(
			state,
			this.hostAllowExternalContent,
			this.optionsController?.getOptions() ?? DEFAULT_VIEWER_OPTIONS,
		);
	}

	/** Redraw after a change to what may be fetched that the store does not hold. */
	private redrawLinkedContent(): void {
		this.lifecycle.chrome.setExternalContentBar(this.externalContentBarInChrome());
		this.renderer.renderThumbnails();
		this.renderer.renderStage();
	}

	/**
	 * Whether this viewer's own chrome draws the security bar. The building blocks' canvas
	 * leaves it to the host shell, which renders it from `externalContent`, as in React.
	 */
	protected showsExternalContentBar(): boolean {
		return true;
	}

	/** Whether the chrome shows the security bar now (`ChromeHost`). */
	externalContentBarInChrome(): boolean {
		return this.showsExternalContentBar() && this.externalContentBarVisible();
	}

	/** A live host `allowExternalContent` (the building blocks): applies to the open deck at once. */
	protected setHostAllowExternalContent(allow: boolean | undefined): void {
		this.hostAllowExternalContent = allow;
		this.redrawLinkedContent();
	}

	/** The read-only recommendation banner's password form "Cancel": closes the prompt without unlocking. */
	cancelReadOnlyPasswordPrompt(): void {
		this.readOnlyActions.cancelPassword();
	}

	/**
	 * Check `password` against the deck's `modifyVerifier`
	 * (`checkModifyPassword`, `ooxml-ui/pptx`); unlocks and closes the prompt
	 * on a match, otherwise leaves the deck locked and reports why. A result
	 * that arrives after a new load or Cancel is dropped.
	 */
	submitReadOnlyPassword(password: string): void {
		void this.checkReadOnlyPassword(password);
	}

	private async checkReadOnlyPassword(password: string): Promise<void> {
		await this.readOnlyActions.submitPassword(password);
		if (!this.destroyed) {
			this.applyEditable(this.effectiveEditable());
		}
	}

	/** Word a signature load notice still on screen in the current locale. */
	private rewordSignatureNotice(): void {
		const { compatToasts, signatures } = this.store.get();
		const notice = signatureLoadNotice(signatureStatusView(signatures, this.currentLocale));
		if (notice && compatToasts.some((toast) => toast.id === SIGNATURE_NOTICE_ID)) {
			this.store.set({
				compatToasts: compatToasts.map((toast) =>
					toast.id === SIGNATURE_NOTICE_ID ? notice : toast,
				),
			});
		}
	}

	/** One compatibility toast's own dismiss button. */
	dismissCompatToast(id: string): void {
		this.store.set({
			compatToasts: this.store.get().compatToasts.filter((toast) => toast.id !== id),
		});
	}

	/** The compatibility toast stack's "Dismiss all" button. */
	dismissAllCompatToasts(): void {
		this.store.set({ compatToasts: [] });
	}

	/**
	 * `ppaction://program` ("Run program"): a running show cannot launch a
	 * local executable, so `presentation-action-runner.ts`'s `runProgram`
	 * callback appends one of these instead, non-blocking, for the toast stack.
	 */
	addRunProgramNotice(notice: RunProgramNotice): void {
		this.store.set({
			runProgramNotices: [...this.store.get().runProgramNotices, notice],
		});
	}

	/** One run-program notice's own dismiss button. */
	dismissRunProgramNotice(id: string): void {
		this.store.set({
			runProgramNotices: this.store.get().runProgramNotices.filter((notice) => notice.id !== id),
		});
	}

	/**
	 * Trust Center > "Confirm before opening external hyperlinks": both a
	 * run-level text hyperlink click and an on-slide Action Setting's
	 * "Hyperlink to a URL" clear this same gate before the URL opens.
	 */
	confirmExternalHyperlink(url: string): boolean | Promise<boolean> {
		if (!shouldConfirmExternalHyperlink(this.optionsController.getOptions(), url)) {
			return true;
		}
		return confirmExternalHyperlinkDialog(url, {
			t: (key) => this.t(key),
			host: this.container,
		});
	}

	setEditTemplateMode(enabled: boolean): void {
		const state = this.store.get();
		if (!state.editable || state.editTemplateMode === enabled) {
			return;
		}
		this.store.set({
			editTemplateMode: enabled,
			selectedElementId: null,
			selectedElementIds: [],
		});
	}

	toggleTemplateEditing(): void {
		this.setEditTemplateMode(!this.store.get().editTemplateMode);
	}

	toggleMasterNavigation(tab?: MasterViewTab): void {
		const patch = toggleMasterView(this.store.get(), tab);
		if (patch) {
			this.store.set(patch);
		}
	}

	undo = (): void => this.editor.undo();
	redo = (): void => this.editor.redo();

	/**
	 * Flip the user's AutoSave preference and report the switch's new state.
	 *
	 * Returns the state the switch must actually show, which is NOT always the
	 * requested one: when the host passed `autosave: false` the preference cannot
	 * exceed that policy, so the toggle is inert and the switch snaps back off.
	 */
	toggleAutosave(): boolean {
		if (this.live.isLive()) this.setLiveEnabled(!this.isAutosaveSwitchOn());
		else this.setAutosaveEnabled(!this.sessions.isAutosavePreferred());
		return this.isAutosaveSwitchOn();
	}

	/**
	 * Whether the host permits the AutoSave switch to change anything. Falls back
	 * to the raw option while the session controllers are still being built (the
	 * chrome mounts before them).
	 */
	isAutosaveToggleAvailable = (): boolean =>
		this.sessions?.getAutosaveActivation().toggleAvailable ?? this.options.autosave !== false;

	/**
	 * The title-bar switch state: the user's preference inside the host ceiling.
	 * Deliberately not {@link isAutosaveEnabled}, which also reports the
	 * read-only gate; a read-only deck must not look like the user turned
	 * AutoSave off. Falls back to the option while the session controllers are
	 * still being constructed (the chrome mounts before them).
	 */
	isAutosaveSwitchOn = (): boolean =>
		(this.sessions && this.getLiveView()
			? this.sessions.isLiveEnabled()
			: this.sessions?.isAutosavePreferred()) ?? this.isAutosaveToggleAvailable();

	/** The live changes of the open file as the title bar shows them; `undefined` without any. */
	getLiveView = (): TitleBarLiveView | undefined =>
		titleBarLiveView(this.live.getSnapshot(), this.store.get().dirty);

	/** The state, the document or the room changed: start, stop or feed the live changes. */
	private syncLive(): void {
		if (this.sessions && !this.destroyed) {
			this.live.sync();
		}
	}

	/**
	 * Live Quick Access Toolbar options for the title-bar strip.
	 *
	 * The chrome is mounted BEFORE the options controller is constructed, so the
	 * very first strip render falls back to the shared defaults; the controller's
	 * `applyAll()` re-renders it from the persisted options moments later.
	 */
	getQuickAccessOptions(): ViewerQuickAccessOptions {
		const controller = this.optionsController as ViewerOptionsController | undefined;
		return controller?.getOptions().quickAccess ?? DEFAULT_VIEWER_OPTIONS.quickAccess;
	}

	/** ScreenTip-styled tooltip for a Quick Access button; see above for timing. */
	quickAccessScreenTip(label: string): string | undefined {
		const controller = this.optionsController as ViewerOptionsController | undefined;
		return controller?.screenTip(label) ?? label;
	}

	/**
	 * File > Options > Advanced > "Properties follow chart data point for
	 * current workbook", read fresh on every category removal. Defaults to
	 * PowerPoint's own default (`true`) before the options controller exists
	 * (same pre-construction timing note as `getQuickAccessOptions`).
	 */
	getChartFollowDataPoint(): boolean {
		const controller = this.optionsController as ViewerOptionsController | undefined;
		return controller?.getOptions().advanced.chartPropertiesFollowDataPoint ?? true;
	}

	/**
	 * The deck's parsed `ppt/tableStyles.xml` map, for the table properties
	 * panel's "Edit style...".
	 */
	getTableStyleMap(): ParsedTableStyleMap | undefined {
		return this.store.get().tableStyleMap;
	}

	/** The current theme colour map (scheme key -> hex), for resolving scheme-based table style colours. */
	getThemeColorMap(): Record<string, string> | undefined {
		const colorScheme = this.store.get().colorScheme;
		return colorScheme ? buildThemeColorMap(colorScheme) : undefined;
	}

	/**
	 * File > Options > Advanced > "Quickly access this number of Recent
	 * Documents" (0-50). Defaults to the schema default before the options
	 * controller exists (same pre-construction timing note as
	 * `getQuickAccessOptions`).
	 */
	/** The host `storage` option (chrome reads Recent and Account usage through it). */
	getStorage(): DocumentStorage | undefined {
		return this.options.storage;
	}

	getRecentPresentationsCount(): number {
		const controller = this.optionsController as ViewerOptionsController | undefined;
		return (
			controller?.getOptions().advanced.recentPresentationsCount ??
			DEFAULT_VIEWER_OPTIONS.advanced.recentPresentationsCount
		);
	}

	canUndo = (): boolean => this.editor.canUndo();
	canRedo = (): boolean => this.editor.canRedo();

	async save(format?: PptxSaveFormat): Promise<Uint8Array> {
		const bytes = await this.editor.save(format);
		this.afterSuccessfulSave(format ?? 'pptx');
		return bytes;
	}

	/**
	 * Save As `format` (host storage sees `saveAs`). A failure (serialising, or the host's storage
	 * rejected) is reported through `onError` and the save-failed notice, and never rejects.
	 */
	async downloadAs(format: PptxSaveFormat, fileName?: string): Promise<void> {
		try {
			await this.editor.downloadAs(format, fileName);
		} catch (error) {
			this.reportSaveFailure(format, error);
			return;
		}
	}

	/** File > Save (host storage sees `save`); failures are reported as in {@link downloadAs}. */
	async downloadPptx(fileName?: string): Promise<void> {
		try {
			await this.editor.downloadPptx(fileName);
		} catch (error) {
			this.reportSaveFailure('pptx', error);
			return;
		}
	}

	/** A failed Save / Save As: the host's `onError`, and the save-failed notice for the user. */
	private reportSaveFailure(format: PptxSaveFormat, error: unknown): void {
		if (isSaveCancelled(error)) return;
		console.error(`[PptxViewer] Save as .${format} failed:`, error);
		this.options.onError?.(saveFailureMessage(error), error);
		this.store.set({ compatToasts: withSaveFailureToast(this.store.get().compatToasts) });
	}

	/**
	 * Options > Accessibility > "feedback with sound" cue, plus Options > Save >
	 * "keep the last AutoRecover version": once a `.pptx` save actually landed,
	 * the crash-recovery snapshot for this file is stale (the real file already
	 * has the work), so it is discarded unless the user asked to keep it.
	 */
	private discardRecoveryAfterHostSave(): void {
		if (shouldDiscardAutosaveOnSuccessfulSave(this.optionsController.getOptions())) {
			void deleteAutosaveSnapshot(
				this.autosaveFilePath(),
				this.documentView().storage,
				'owned',
			).catch(() => {
				// The host save succeeded; recovery cleanup is best-effort here.
			});
		}
	}

	private afterSuccessfulSave(format: PptxSaveFormat): void {
		this.optionsController.notifyActionSuccess();
		if (
			format === 'pptx' &&
			shouldDiscardAutosaveOnSuccessfulSave(this.optionsController.getOptions())
		) {
			void deleteAutosaveSnapshot(
				this.autosaveFilePath(),
				this.documentView().storage,
				'owned',
			).catch(() => {
				// Saving succeeded; recovery cleanup is best-effort here.
			});
		}
	}

	/** What a save waits for: the rest of a deck that opened early, or a macro that runs. */
	private whenWhole(): Promise<void> | undefined {
		return this.loading.whenDeckLoaded() ?? presentationMacrosIdle(() => this.loading.getHandler());
	}

	/**
	 * Host `onContentChange`: serialise the deck after each committed edit. Calls the editor's
	 * `save` directly so no save side effects (recovery cleanup, success cue) run.
	 */
	private contentChangeWaits = false;
	private emitContentChange(): void {
		const onContentChange = this.options.onContentChange;
		if (!onContentChange || this.contentChangeWaits) {
			return;
		}
		const waiting = this.whenWhole();
		// While the rest of the deck parses or a macro runs, any number of edits make one serialisation.
		this.contentChangeWaits = Boolean(waiting);
		const save = () => {
			this.contentChangeWaits = false;
			return this.editor.save();
		};
		void (
			waiting?.then(save, () => {
				// The load reported its own failure, or another deck was opened: nothing to hand over.
				this.contentChangeWaits = false;
				return undefined;
			}) ?? save()
		).then(
			(content) => content && onContentChange(content),
			(error: unknown) => {
				this.options.onError?.(error instanceof Error ? error.message : String(error), error);
			},
		);
	}

	/** IndexedDB key for this deck's AutoRecover snapshot. */
	private autosaveFilePath(): string {
		const view = this.documentView();
		return resolveAutosaveFileKey(view.filePath ?? view.documentKey, view.fileName);
	}

	/** File > Options > Save > "cache retention": a one-time sweep on mount. */
	private async pruneExpiredCache(): Promise<void> {
		// With a host recovery store it sweeps that store, only when it lists its copies.
		await pruneExpiredAutosaveSnapshots(
			this.optionsController.getOptions(),
			this.options.storage,
		).catch(() => {
			// Best-effort background maintenance; a blocked store just skips it.
		});
	}

	deleteSelected = (): void => this.editor.deleteSelected();

	// exportSlidePng / exportPdf / exportGif / exportVideo / print are
	// inherited from ViewerExportHost (see export-lifecycle.ts).

	getSelectedElementId = (): string | null => this.editor.getSelectedElementId();

	async enterPresentation(): Promise<void> {
		// Every "from current slide" way into the show (status-bar button, ribbon
		// From Current Slide, Shift+F5, `setMode('present')`, mobile toolbar) seeds
		// the presentation index here, not the raw active slide: a deck authored
		// with `p:showPr/p:sldRg` or a custom show can have an active slide the
		// show does not include. "From Beginning" already lands on
		// `firstShowSlideIndex()` before calling this, which this leaves alone
		// (it is by definition already in the show).
		this.controls.goToSlide(this.controls.presentationEntryIndex());
		if (!this.store.get().presenting) {
			this.presenterSession.startTimer();
			// A console opened from the editor has already painted the last show's time.
			this.presenterView?.syncSnapshot();
		}
		await this.lifecycle.presentation.enter();
	}

	async exitPresentation(): Promise<void> {
		// An audience display mirrors the presenter's screen: Escape, leaving
		// fullscreen and the advance past the end screen must never hand the room
		// the editing chrome.
		if (!mayLeaveSlideShow()) {
			return;
		}
		await this.lifecycle.presentation.exit();
	}

	getRegistry = (): ElementRendererRegistry => this.registry;
	getHandler = (): PptxHandler | null => this.loading.getHandler();

	startCollaboration(config: CollaborationInput): Promise<void> {
		return this.sessions.startCollaboration(config);
	}

	stopCollaboration = (): void => this.sessions.stopCollaboration();
	getCollaborationStatus = (): ConnectionStatus => this.sessions.getCollaborationStatus();
	getCollaborationState = (): CollaborationState => this.sessions.getCollaborationState();

	autosaveNow(): Promise<void> {
		return this.sessions.autosaveNow();
	}

	setAutosaveEnabled(enabled: boolean): void {
		this.sessions.setAutosaveEnabled(enabled);
		if (this.live.isLive() && this.isAutosaveToggleAvailable()) {
			// Remembered like the other File > Options choices, which are applied again later.
			this.optionsController?.notifyAutosaveEnabled(enabled);
			this.syncLive();
		}
		// Reflect what the session actually accepted, not what was asked for.
		this.lifecycle.chrome.titleBar?.setAutosaveEnabled(this.isAutosaveSwitchOn());
	}

	isAutosaveEnabled = (): boolean => this.sessions.isAutosaveEnabled();

	/** Turns the live changes of the open file on or off, as the AutoSave switch does. */
	setLiveEnabled = (isEnabled: boolean): void => {
		if (!this.live.isLive()) return;
		if (this.isAutosaveToggleAvailable()) return this.setAutosaveEnabled(isEnabled);
		// The host allows no recovery copies, which says nothing about live changes.
		this.sessions.setLiveEnabled(isEnabled);
		this.syncLive();
		this.lifecycle.chrome.titleBar?.setAutosaveEnabled(this.isAutosaveSwitchOn());
	};

	openBroadcast(): void {
		if (this.customization.isDialogAvailable('broadcast')) {
			this.sessions.openBroadcast();
		}
	}

	openShare(): void {
		if (this.customization.isDialogAvailable('share')) {
			this.sessions.openShare();
		}
	}

	destroy(): void {
		this.releaseSvgIdScope?.();
		if (this.destroyed) {
			return;
		}
		this.destroyed = true;
		clearTimeout(this.chromeRebuildTimer);
		this.stageRedraw.destroy();
		this.live.dispose();
		this.commentRead?.dispose();
		this.unsubscribeSaveProgress?.();
		this.unsubscribeChartEngine?.();
		this.slidePackageClipboard.dispose();
		this.vba.dispose();
		this.customization.destroy();
		this.dialogRegions?.destroy();
		// File > Options > Save > "clear cache on close": wipe recovery snapshots
		// before the options store that answers the question is disposed below.
		if (shouldClearAutosaveCacheOnClose(this.optionsController.getOptions())) {
			clearClosedAutosaveSnapshot(this.autosaveFilePath(), this.documentView().storage);
		}
		this.aiChat?.destroy();
		this.aiChat = null;
		this.aiFocus = null;
		this.contextMenu?.destroy();
		this.contextMenu = null;
		this.canvasContextMenu?.destroy();
		this.canvasContextMenu = null;
		this.pasteOptionsToolbar?.destroy();
		this.pasteOptionsToolbar = null;
		this.rulers?.destroy();
		this.rulers = null;
		this.parityWorkflows.closeReadingView();
		this.parityWorkflows.closeOutlineView();
		this.parityWorkflows.closeNotesPage();
		this.detachLiveShow?.();
		this.designer.dispose();
		this.coach.dispose();
		this.narration.dispose();
		this.showCaptions?.detach();
		this.presenterSession.dispose();
		this.renderer.disposePackageDisplay();
		this.sessions.destroy();
		this.optionsController.dispose();
		this.detachSignatureWarning?.();
		this.detachOutlineFonts?.();
		this.detachFontDownloads?.();
		this.detachAccessibilityStatus?.();
		this.detachExternalContentOption?.();
		this.loading.invalidate();
		this.editor.destroy();
		this.annotations.dispose();
		this.exporter.destroy();
		this.hostFonts?.dispose();
		this.embeddedFontsSheet?.dispose();
		this.embeddedFontsSheet = null;
		this.webfontsToken++;
		this.outlineFonts.release();
		removeGoogleWebfontsLink(this.doc);
		unmountChrome(this.lifecycle, () => this.editor?.detachChrome());
		this.chromeRegions?.destroy();
		this.loading.releaseLoaded();
	}

	/** File > Options > Save > "Delete cached files": drop recovery snapshots. */
	private clearOptionsCache(): void {
		void clearAutosaveSnapshots(this.options.storage).catch(() => {
			// Browser lifecycle cleanup cannot report a storage failure.
		});
	}

	/**
	 * The six 3D opt-in flags this host was constructed with, ANDed against
	 * File > Options > Advanced > "Disable 3D rendering". Read fresh (never
	 * cached) so a mid-session toggle reaches the very next render/export.
	 */
	private effective3DFlags(): Rendering3DFlags {
		return resolve3DRenderingFlags(
			{
				smartArt3D: this.options.smartArt3D ?? false,
				surfaceChart3D: this.options.surfaceChart3D ?? false,
				barChart3D: this.options.barChart3D ?? false,
				lineChart3D: this.options.lineChart3D ?? false,
				areaChart3D: this.options.areaChart3D ?? false,
				pieChart3D: this.options.pieChart3D ?? false,
			},
			this.optionsController.getOptions(),
		);
	}

	/** The host options with the UI customisation folded in (read on every chrome mount). */
	getChromeOptions(): PptxViewerOptions {
		return this.customization.getChromeOptions();
	}

	/**
	 * Set PowerPoint's Ribbon Display Options from the host: `always` (the docked ribbon), `tabs`
	 * (the tab row; a tab shows its commands over the slide) or `fullScreen` (no title bar or
	 * ribbon until the strip at the top is pressed). `onRibbonDisplayChange` is not called.
	 */
	setRibbonDisplay(mode: RibbonDisplayMode): void {
		this.ribbonDisplay.setMode(mode);
	}

	getRibbonDisplay(): RibbonDisplayMode {
		return this.ribbonDisplay.getSnapshot().mode;
	}

	/** Replace the host's ribbon tabs (the `ribbonAddIns` option); an empty list removes them. */
	setRibbonAddIns(tabs: readonly RibbonAddInTab[]): void {
		this.ribbonAddIns = tabs ?? [];
		this.lifecycle?.chrome.ribbon?.setRibbonAddIns(this.ribbonAddIns);
	}

	/** What the region hosts need from the viewer: context, change subscription. */
	getRegionSupport(): RegionSupport {
		this.regionSupport ??= createRegionSupport({
			viewer: this,
			store: this.store,
			getOptionsStore: () => this.optionsController?.optionsStore,
			getResolved: () => this.customization.getResolved(),
			getLocale: () => this.currentLocale,
		});
		return this.regionSupport;
	}

	/** The region set of the chrome's panels; it survives chrome rebuilds. */
	getChromeRegions(): RegionSet {
		this.chromeRegions ??= createRegionSet(this.getRegionSupport());
		return this.chromeRegions;
	}

	/** The region set of the dialogs (Options, Share, Broadcast, Print). */
	private getDialogRegions(): RegionSet {
		this.dialogRegions ??= createRegionSet(
			this.getRegionSupport(),
			() => this.lifecycle?.chrome.root,
		);
		return this.dialogRegions;
	}

	/** The live resolved UI customisation (every render site reads this). */
	getResolvedCustomization(): ResolvedCustomization {
		return this.customization.getResolved();
	}

	/**
	 * Rebuild the chrome once the user is not typing (on the slide, in a SmartArt node or in the
	 * notes) or pressing anything: a rebuild closes the editor and takes the pressed button away, and a long deck finishes loading
	 * (which changes the customisation) while they work.
	 */
	private rebuildChromeWhenIdle(): void {
		clearTimeout(this.chromeRebuildTimer);
		// An editor that may no longer change anything is not worth waiting for.
		const busy = this.effectiveEditable()
			? '[data-inline-editor], textarea:focus, [contenteditable]:focus, :active'
			: ':active';
		if (this.stageRedraw.busy() || this.container.querySelector(busy)) {
			this.chromeRebuildTimer = setTimeout(
				() => this.rebuildChromeWhenIdle(),
				CHROME_REBUILD_POLL_MS,
			);
			return;
		}
		this.rebuildChrome();
	}

	/** Rebuild the whole chrome (locale switch, customisation change) and re-wire it. */
	private rebuildChrome(): void {
		// The chrome root owns fullscreen and the presenter console. Keep it mounted
		// through the show, but apply changes to the visible controls immediately.
		if (this.store.get().presenting || this.presenterView) {
			this.pendingChromeRebuild = true;
			this.presenterView?.syncSnapshot();
			this.showCaptions?.sync();
			return;
		}
		this.pendingChromeRebuild = false;
		clearTimeout(this.chromeRebuildTimer);
		const slideList = () =>
			this.lifecycle.chrome.root.querySelector('[data-pptx-chrome="slide-list"]');
		const scrolledTo = slideList()?.scrollTop ?? 0;
		const keepRailFocus = railHasFocus(slideList());
		this.remountChrome();
		this.editor.attachChrome();
		this.setupContextMenu();
		this.setupAiChat();
		this.sessions.remountUi();
		this.renderer.renderAll();
		// The new list starts at the current slide; the user may have scrolled away from it.
		const list = slideList();
		if (list) {
			list.scrollTop = scrolledTo;
			if (keepRailFocus) {
				focusCurrentRow(list);
			}
		}
	}

	private remountChrome(): void {
		// Live region hosts are parked, not destroyed: the new chrome adopts those whose
		// renderer is unchanged and `mountChrome` sweeps the rest.
		unmountChrome(this.lifecycle, () => this.editor?.detachChrome(), { keepRegions: true });
		this.lifecycle = mountChrome(buildMountChromeDeps(this));
		this.lifecycle.chrome.ribbon?.setRibbonAddIns(this.ribbonAddIns);
		this.lifecycle.chrome.ribbon?.syncRibbonDisplay();
		// Re-apply option-driven chrome behavior (ribbon visibility, ScreenTips,
		// quick access) against the freshly mounted chrome.
		this.optionsController.applyAll();
		this.syncAccessibilityStatus();
		this.commentRead?.sync();
	}
}

/** Create a PowerPoint viewer inside `container` (see {@link PptxViewerOptions}). */
export function createPptxViewer(
	container: HTMLElement,
	options: PptxViewerOptions = {},
): PptxViewerInstance {
	return new PptxViewer(container, options);
}
