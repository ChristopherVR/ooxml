/**
 * PowerPoint Viewer Plugin: Top-level Orchestrator Component.
 *
 * This is the main entry point for rendering and editing PowerPoint (.pptx) files.
 * It composes the full viewer UI from sub-components (toolbar, canvas, dialogs,
 * overlays, presentation layer) and delegates business logic to a collection of
 * custom hooks:
 *
 * - `useViewerState` -- all mutable editor state (slides, selection, mode, etc.)
 * - `useDerivedSlideState` -- computed values derived from state (visible indexes, sections)
 * - `useZoomViewport` -- zoom level and viewport DOM ref management
 * - `useEditorHistory` -- undo/redo snapshot stack
 * - `usePresentationSetup` -- slideshow mode + annotation handling
 * - `useViewerDialogs` -- dialog open/close state and callbacks
 * - `useEditorOperations` -- element manipulation, insert, canvas, find/replace
 * - `useViewerIntegration` -- I/O, export, print, pointers, clipboard, lifecycle
 *
 * The component exposes a `PowerPointViewerHandle` via `forwardRef` so host
 * applications can call `getContent()` to retrieve the current file bytes.
 */
import type {
	SlidePackageClipboard,
	CloudFileProvider,
	CloudOpenedFile,
	CollabLoadOrigin,
	CollaborationHistoryTarget,
	CollaborationLivePatcher,
	ConnectionStatus,
	DeckSaveState,
	RibbonAddInTab,
	ViewerAddinStatus,
	ViewerSettings,
} from 'ooxml-ui/pptx';
import {
	createCloudDocumentController,
	trackCollaborationSave,
	createSaveProgressController,
	createSlidePackageClipboard,
	tableStyleSaveOptions,
	applyAutoCorrectToEdit,
	attachViewerHyperlinks,
	attachDrawCanvas,
	createDrawCanvasPort,
	notifyDrawCanvas,
	confirmExternalHyperlinkDialog,
	applyPreferenceToOptions,
	deleteAutosaveSnapshot,
	createDeckReplacement,
	isCleanAfterSave,
	isDialogAvailable,
	isCopyAllowed,
	isEditingAllowed,
	isFeatureEnabled,
	isPanelVisible,
	mergeHostFontFamilies,
	playFeedbackSound,
	RIBBON_SCOPE_ATTR,
	hasNamedSaveTarget,
	saveFailureMessage,
	savedPresentationRevision,
	withSaveFailureToast,
	NEW_WHILE_SHARED_TOAST,
	readStoredViewerPrefs,
	resolve3DRenderingFlags,
	resolveAllowExternalContent,
	resolveEffectiveGoogleFonts,
	resolveAutosaveActivation,
	resolveAutosaveIntervalMs,
	resolveHistoryDepth,
	resolveImageResolutionScale,
	resolvePdfExportSettings,
	resolveOptionRootClasses,
	resolveSlideSizeSelection,
	areCaptionsOn,
	toggleCaptions,
	resolveViewerRootOptions,
	shouldDiscardAutosaveOnSuccessfulSave,
	shouldShowAutosaveRecoveryPrompt,
	shouldConfirmExternalHyperlink,
	slideShowChrome,
	resolveAutosaveIntervalSeconds,
	resolveCloudDocumentView,
	resolveCollaborationConfig,
	viewerOptionsToPreferences,
	writeStoredViewerPrefs,
	installTouchPress,
	readSlideShowOption,
	historyPackage,
	clampMasterViewTarget,
} from 'ooxml-ui/pptx';
import type { DocumentSaveReason, HistoryTheme } from 'ooxml-ui/pptx';
import { installSvgIdScope } from 'ooxml-ui/pptx';
import { hostAudienceDeckSession, loadPresenterSessionDeck } from 'ooxml-ui/pptx';
import type { PptxElement, PptxSaveFormat, PptxSlide, PptxTheme } from 'pptx-viewer-core';
import { buildThemeColorMap } from 'pptx-viewer-core';
import {
	forwardRef,
	useCallback,
	useEffect,
	useLayoutEffect,
	useMemo,
	useReducer,
	useRef,
	useState,
} from 'react';

import {
	THEME_CATALOG,
	ViewerThemeProvider,
	resolveThemeCatalogEntry,
	useThemeStyle,
} from '../theme';
// Components
import {
	LoadingState,
	ErrorState,
	ViewerOverlays,
	ViewerBottomPanels,
	ShareDialog,
	BroadcastDialog,
	PasteSpecialDialog,
	PasteOptionsToolbar,
} from './components';
// Collaboration
import { AutosaveRecoveryDialog } from './components/AutosaveRecoveryDialog';
import { ChartFormatContext } from './components/chart-format-context';
import {
	CollaborationProvider,
	useCollaboration,
	CollaborationStatusIndicator,
	FollowModeBar,
} from './components/collaboration';
import { CommentReadContext } from './components/comment-read-context';
import { CompatibilityToasts } from './components/CompatibilityToasts';
import { EditorChromeStyle } from './components/EditorChromeStyle';
import { ElementRenderErrorScope } from './components/ElementErrorBoundary';
import { Rendering3DFlagsContext } from './components/elements/rendering-3d-flags-context';
import {
	PlayNarrationsContext,
	ShowMediaControlsContext,
} from './components/elements/show-media-controls-context';
import { ExternalContentBar } from './components/ExternalContentBar';
import { HeaderFooterPanel } from './components/HeaderFooterPanel';
import { FormatPaneContext } from './components/inspector/format-pane-context';
import { RecentColorsProvider } from './components/inspector/RecentColorsContext';
import { ThemeColorMapProvider } from './components/inspector/ThemeColorMapContext';
import { LinkedContentContext } from './components/linked-content-context';
import { MobileChromeOverlay } from './components/mobile/MobileChromeOverlay';
import { ReadOnlyBanner } from './components/ReadOnlyBanner';
import { RibbonGalleryCommandsContext } from './components/ribbon-gallery-context';
import {
	RibbonCustomizationStyle,
	useRibbonScopeToken,
} from './components/RibbonCustomizationStyle';
import { RunProgramNotices } from './components/RunProgramNotices';
import { SettingsDialog } from './components/SettingsDialog';
import { ShapeFormatContext } from './components/shape-format-context';
import { AccountAuthContext } from './components/toolbar/account-auth-context';
import { RibbonAddInsContext } from './components/toolbar/ribbon-add-ins';
import { ViewerCloudFilesContext } from './components/viewer-cloud-files-context';
import type { ViewerCloudFiles } from './components/viewer-cloud-files-context';
import { ViewerCustomizationContext } from './components/viewer-customization-context';
import { ViewerStorageContext } from './components/viewer-storage-context';
import { ViewerDialogGroup } from './components/ViewerDialogGroup';
import { ViewerMainContent } from './components/ViewerMainContent';
import { ViewerOptionsProvider } from './components/ViewerOptionsProvider';
import { ViewerPresentationLayer } from './components/ViewerPresentationLayer';
import { ViewerRegionBaseContext } from './components/ViewerRegion';
import type { ViewerRegionBase } from './components/ViewerRegion';
import { ViewerToolbarSection } from './components/ViewerToolbarSection';
import { useAiBridge } from './hooks/ai/useAiBridge';
import { useAiPanelController } from './hooks/ai/useAiPanelController';
import { useBroadcastFollower, useFollowMode } from './hooks/collaboration';
import { useRoomSlidesSetter, useRoomTemplateSetter } from './hooks/collaboration/show-room-slides';
import { useActiveSlidePresence } from './hooks/collaboration/useActiveSlidePresence';
import { useCollaborationDocumentSync } from './hooks/collaboration/useCollaborationDocumentSync';
import { useCollaborationStateReport } from './hooks/collaboration/useCollaborationStateReport';
import { usePackageBackedSlides } from './hooks/collaboration/usePackageBackedSlides';
import type { RoomLayoutArtworkInput } from './hooks/collaboration/useRoomLayoutArtwork';
import { useAutosaveCacheMaintenance } from './hooks/useAutosaveCacheMaintenance';
import { useChartFormatCommands } from './hooks/useChartFormatCommands';
import { CoachProvider, useCoach } from './hooks/useCoach';
import { useCommentReadState } from './hooks/useCommentReadState';
import {
	type UseCompatibilityToastsStateResult,
	useCollaborationRefusalToast,
	useCompatibilityToastsState,
	useSignatureNotice,
	useRemoteValueToast,
} from './hooks/useCompatibilityToastsState';
import { useController } from './hooks/useController';
import { useDeckStyleHost } from './hooks/useDeckStyleHost';
import { useDerivedSlideState } from './hooks/useDerivedSlideState';
import { DesignerProvider, useDesigner } from './hooks/useDesigner';
import { useEditorHistory } from './hooks/useEditorHistory';
import { useEditorOperations } from './hooks/useEditorOperations';
import { useExternalContentConsent } from './hooks/useExternalContentConsent';
import { useIsMobile } from './hooks/useIsMobile';
import { useLayoutSwitching } from './hooks/useLayoutSwitching';
import { useLiveDocument, useLiveDocumentController } from './hooks/useLiveDocument';
import { useLoadNotifications } from './hooks/useLoadNotifications';
import { useMasterViewCrud } from './hooks/useMasterViewCrud';
import { NarrationProvider, useNarration } from './hooks/useNarration';
import { usePresentationSetup } from './hooks/usePresentationSetup';
import { useReadOnlyRecommendationState } from './hooks/useReadOnlyRecommendationState';
import { useRecentColorsSync } from './hooks/useRecentColorsSync';
import { useReducedMotion } from './hooks/useReducedMotion';
import { useReportOnChange } from './hooks/useReportOnChange';
import { useResizablePanels } from './hooks/useResizablePanels';
import { useRibbonDisplayController } from './hooks/useRibbonDisplayController';
import { useRibbonGalleryCommands } from './hooks/useRibbonGalleryCommands';
import { useRunProgramNoticesState } from './hooks/useRunProgramNoticesState';
import { useShapeFormatCommands } from './hooks/useShapeFormatCommands';
import { useClearSelectionOnSlideChange } from './hooks/useSlideChangeSelection';
import { useSmartArtLayoutSwitch } from './hooks/useSmartArtLayoutSwitch';
import { useTouchGestures } from './hooks/useTouchGestures';
import { useViewerCustomization } from './hooks/useViewerCustomization';
import { useViewerDialogs } from './hooks/useViewerDialogs';
import { useViewerIntegration } from './hooks/useViewerIntegration';
import { useViewerOptions } from './hooks/useViewerOptions';
// Hooks
import { useViewerState } from './hooks/useViewerState';
import { useViewPreferencesSync } from './hooks/useViewPreferencesSync';
import { useZoomViewport } from './hooks/useZoomViewport';
import { ViewerI18nRoot, useViewerLocaleControls } from './i18n/root';
import { useTranslation } from './i18n/use-translation';
import type { PowerPointViewerProps, PowerPointViewerHandle } from './types';
import { cn } from './utils';
import { withDisplayName } from './utils/display-name';

export type { PowerPointViewerProps, PowerPointViewerHandle } from './types';
export { getAnimationInitialStyle } from './utils/animation';

/* ------------------------------------------------------------------ */
/*  Component                                                         */
/* ------------------------------------------------------------------ */

/** Stable empty list, so a viewer without host tabs never re-renders its ribbon for them. */
const NO_RIBBON_ADD_INS: readonly RibbonAddInTab[] = [];
const NO_FILE_PROVIDERS: readonly CloudFileProvider[] = [];

/**
 * The viewer component before its display name is set; see {@link PowerPointViewer}. It only
 * resolves the language: hooks read context from above the component that calls them, so the
 * translation state is provided here and every hook of the body below already translates.
 */
const PowerPointViewerComponent = /* @__PURE__ */ forwardRef<
	PowerPointViewerHandle,
	PowerPointViewerProps
>(
	// oxlint-disable-next-line prefer-arrow-callback -- named fn gives the forwardRef component its displayName
	function PowerPointViewer(props, ref) {
		return (
			<ViewerI18nRoot
				defaultLocale={props.defaultLocale}
				availableLocales={props.availableLocales}
				onLocaleChange={props.onLocaleChange}
			>
				<ElementRenderErrorScope onElementRenderError={props.onElementRenderError}>
					<PowerPointViewerBody {...props} ref={ref} />
				</ElementRenderErrorScope>
			</ViewerI18nRoot>
		);
	},
);

/** Everything below the language root: state, hooks and the editor chrome. */
const PowerPointViewerBody = /* @__PURE__ */ forwardRef<
	PowerPointViewerHandle,
	PowerPointViewerProps
>(
	// oxlint-disable-next-line prefer-arrow-callback -- named fn gives the forwardRef component its displayName
	function PowerPointViewerBody(props, ref) {
		const {
			content: incomingContent,
			fonts,
			ribbonDisplay,
			onRibbonDisplayChange,
			filePath: hostFilePath,
			fileName: hostFileName,
			canEdit: canEditProp = false,
			readOnly = false,
			autosave: hostAutosave,
			autosaveIntervalMs: hostAutosaveIntervalMs,
			storage: hostStorage,
			fileProviders,
			onContentChange,
			onDirtyChange,
			onActiveSlideChange,
			onModeChange,
			onZoomChange,
			onSelectionChange,
			onSlideCountChange,
			onLoad,
			onPartialLoad,
			onError,
			onOpenFile: hostOpenFile,
			onNewFile,
			theme,
			defaultThemeKey,
			availableThemes,
			onThemeChange,
			accountAuth,
			authorName,
			collaboration: collaborationInput,
			onStartCollaboration,
			onStopCollaboration,
			onCollaborationChange,
			onCollaborationStatus,
			onPdfExportReport,
			onAutosave,
			onAutosaveToggle,
			onAutosaveStatus,
			onLiveStatus,
			onAutosaveRecovery,
			onChange,
			onPropertiesChange,
			onNotesUpdate,
			onPresentationChange,
			shareDefaults,
			smartArt3D = false,
			surfaceChart3D = false,
			barChart3D = false,
			lineChart3D = false,
			areaChart3D = false,
			pieChart3D = false,
			hiddenActions: legacyHiddenActions,
			ribbonAddIns,
			ai,
			customization,
			initialSlide,
			googleFonts,
			listConversionScope,
			allowExternalContent,
			limits,
			presenterSession,
		} = props;
		// A file opened from a File > Open cloud place brings its own storage, name and edit right
		// until another document is loaded (shared `render/cloud-open`).
		const cloudDocument = useMemo(() => createCloudDocumentController(), []);
		const { file: cloudFile, created: createdDocument } = useController(cloudDocument);
		const documentView = resolveCloudDocumentView(
			cloudFile,
			{
				storage: hostStorage,
				canEdit: canEditProp && !readOnly,
				fileName: hostFileName,
				filePath: hostFilePath,
			},
			createdDocument,
		);
		const {
			storage: viewerStorage,
			fileName,
			filePath,
			documentKey,
			// `readOnly` takes editing away from a host that also allows it.
			canEdit: hostCanEdit,
		} = documentView;
		// Saves to the host's storage report their steps (upload, merge) to the status bar.
		const saveProgress = useMemo(() => createSaveProgressController(), []);
		const saveProgressState = useController(saveProgress);
		const storage = useMemo(
			() => (viewerStorage ? saveProgress.wrap(viewerStorage) : viewerStorage),
			[viewerStorage, saveProgress],
		);
		const collaboration = resolveCollaborationConfig(collaborationInput);
		// `showToolbar` / `showThumbnails` / `showCompatibilityToasts` defaults are
		// shared with every binding.
		const rootOptions = resolveViewerRootOptions(props);

		// One id scheme for every painted copy of a slide: see `installSvgIdScope`.
		useEffect(() => installSvgIdScope(), []);
		// The host `fonts` are registered by `useViewerIntegration` (`useHostFonts`), ahead of the
		// deck load it runs, and removed on unmount.

		// ── Theme catalog (File > Options > Appearance) ────────────────
		// `theme` always wins when the host supplies it directly (fully
		// backward compatible); otherwise the internally-managed `themeKey`
		// resolves through the catalog. Falls back to a persisted localStorage
		// choice, then the catalog's `'default'` entry (the built-in theme).
		const [themeKey, setThemeKey] = useState<string>(
			() => defaultThemeKey ?? readStoredViewerPrefs().themeKey ?? 'default',
		);
		const themeCatalog = availableThemes ?? THEME_CATALOG;
		const effectiveTheme = theme ?? resolveThemeCatalogEntry(themeKey, themeCatalog);
		const handleThemeChange = useCallback(
			(key: string) => {
				setThemeKey(key);
				if (onThemeChange) {
					onThemeChange(key);
				} else {
					writeStoredViewerPrefs({ themeKey: key });
				}
			},
			[onThemeChange],
		);

		const themeStyle = useThemeStyle(effectiveTheme);

		// ── Custom fonts (File > Options > Fonts) ──────────────────────
		// Families the user registered from a local font file this session.
		// Held here rather than in a module-level global so several viewers on
		// one page keep their own lists, and so nothing survives a reload: the
		// font binary is the user's, not ours to persist.
		const [customFontFamilies, setCustomFontFamilies] = useState<string[]>([]);
		const handleCustomFontRegistered = useCallback((family: string) => {
			setCustomFontFamilies((current) =>
				current.includes(family) ? current : [...current, family],
			);
		}, []);

		// ── Locale (File > Options > Language) ─────────────────────────
		// Resolved by `ViewerI18nRoot` above this component (the host's react-i18next
		// instance, `defaultLocale`, the stored choice and `onLocaleChange`).
		const { t, locale: displayLanguage } = useTranslation();
		const {
			localeCode,
			locales: resolvedLocales,
			selectLocale: handleLocaleChange,
			languageSelectable,
		} = useViewerLocaleControls();

		// Local content state -- synced from incoming prop but may diverge during editing.
		const [content, setContent] = useState<ArrayBuffer | Uint8Array | null>(incomingContent);
		/**
		 * Who chose the deck now loading. A collaboration room may replace the
		 * host's own deck (a late joiner whose bootstrap parse lands after the
		 * room's slides) but never a file the user opened during the session,
		 * which used to vanish the moment it finished parsing.
		 */
		const [loadOrigin, setLoadOrigin] = useState<CollabLoadOrigin>('bootstrap');
		// File > New, Open, Recent and the cloud places: whether to ask, and what still applies.
		const replacedDeckRef = useRef({
			isDirty: false,
			newOpensAsFile: false,
			discardEdits: (): void => undefined,
			root: (): HTMLElement | null => null,
			slide: 0,
			goTo: (_index: number): void => undefined,
			isShared: false,
		});
		const replacementHostRef = useRef({ t, onError, onNewFile, refusesNew: (): boolean => false });
		replacementHostRef.current = { ...replacementHostRef.current, t, onError, onNewFile };
		const [liveDocument, liveHostRef] = useLiveDocumentController();
		const deckReplacement = useMemo(
			() =>
				createDeckReplacement({
					live: liveDocument,
					isDirty: () => replacedDeckRef.current.isDirty,
					saves: saveProgress,
					dialog: () => ({
						t: replacementHostRef.current.t,
						host: replacedDeckRef.current.root(),
					}),
					onError: (message) => replacementHostRef.current.onError?.(message),
					stored: {
						load: (bytes) => {
							setLoadOrigin('user');
							setContent(bytes);
						},
						slide: () => replacedDeckRef.current.slide,
						goTo: (index) => replacedDeckRef.current.goTo(index),
						isShared: () => replacedDeckRef.current.isShared,
						documents: cloudDocument,
					},
				}),
			[saveProgress, cloudDocument, liveDocument],
		);
		useEffect(() => deckReplacement.loadStarted(), [content, deckReplacement]);
		// Re-sync when the parent provides a new content buffer (e.g. file reload).
		useEffect(() => {
			setContent(incomingContent);
			setLoadOrigin('bootstrap');
			// The host may only be handing back what `onContentChange` gave it.
			cloudDocument.hostContent(incomingContent);
		}, [incomingContent, cloudDocument]);

		// An audience window whose host hands the deck over itself (`presenterSession.loadDeck`,
		// for a viewer in a sandboxed frame) and passed no `content`: read it once, on mount.
		const presenterSessionRef = useRef(presenterSession);
		useEffect(() => {
			const sessionId = hostAudienceDeckSession(
				presenterSessionRef.current,
				incomingContent != null,
			);
			if (!sessionId) {
				return;
			}
			let cancelled = false;
			void loadPresenterSessionDeck(presenterSessionRef.current, sessionId).then(
				(bytes) => {
					if (bytes && !cancelled) setContent(bytes);
				},
				() => {
					if (!cancelled) onError?.(t('pptx.viewer.loadError'));
				},
			);
			return () => {
				cancelled = true;
			};
			// Mount only: the audience session is fixed for the life of this window.
			// eslint-disable-next-line react-hooks/exhaustive-deps
		}, []);

		// File ▸ Open: let the host override (`onOpenFile` prop); otherwise fall
		// back to a built-in native picker that loads the chosen deck in place.
		const handleOpenFile = useCallback(() => {
			if (hostOpenFile) {
				hostOpenFile();
				return;
			}
			void deckReplacement.openDevice((buffer) => {
				cloudDocument.clear();
				setLoadOrigin('user');
				setContent(buffer);
			});
		}, [hostOpenFile, cloudDocument, deckReplacement]);
		// File > Open > a cloud place: load the bytes like any open, then let the file's storage,
		// name and edit right apply.
		const handleOpenCloudFile = useCallback(
			(file: CloudOpenedFile) => {
				void deckReplacement.open({
					read: () => file,
					load: () => {
						setLoadOrigin('user');
						setContent(file.bytes);
						cloudDocument.open(file);
					},
				});
			},
			[cloudDocument, deckReplacement],
		);
		const cloudFiles = useMemo<ViewerCloudFiles>(
			() => ({
				providers: fileProviders ?? NO_FILE_PROVIDERS,
				open: handleOpenCloudFile,
			}),
			[fileProviders, handleOpenCloudFile],
		);
		const handleOpenRecentFile = useCallback(
			(key: string) => {
				void deckReplacement.openRecent(key, hostStorage, (bytes) => {
					cloudDocument.clear();
					setLoadOrigin('user');
					setContent(bytes);
				});
			},
			[hostStorage, cloudDocument, deckReplacement],
		);
		const restoreVersion = useCallback(
			(bytes: Uint8Array) => void deckReplacement.restoreVersion(bytes, setContent),
			[deckReplacement],
		);

		// File > New opens like a file while a deck loads or after its load failed (there is no
		// package whose slides could be swapped), in Protected View, and when the open document has
		// a file or name to save to, which Undo could not give back.
		const createdContentRef = useRef<Uint8Array | null>(null);
		const startNewDocument = useCallback(
			() => cloudDocument.startNew({ fileName: hostFileName, filePath: hostFilePath }),
			[cloudDocument, hostFileName, hostFilePath],
		);
		const handleNewPresentation = useCallback(
			(templateId: string, swap: () => void) => {
				const host = replacementHostRef.current;
				if (host.onNewFile) {
					host.onNewFile(templateId);
					return;
				}
				if (host.refusesNew()) return;
				void deckReplacement.create({
					templateId,
					opensAsFile: () => replacedDeckRef.current.newOpensAsFile,
					undoable: true,
					swap,
					load: (bytes) => {
						replacedDeckRef.current.discardEdits();
						startNewDocument();
						setLoadOrigin('user');
						createdContentRef.current = bytes;
						setContent(bytes);
					},
				});
			},
			[startNewDocument, deckReplacement],
		);

		// ── File > Options store ─────────────────────────────────────
		// Declared here (rather than alongside the legacy ViewerSettings sync
		// further down) because Protected View, just below, has to gate
		// `canEdit` before `useViewerState` and the autosave activation read it.
		const { optionsStore, options: viewerOptions } = useViewerOptions();
		// Host UI customisation (the `customization` prop + handle helpers).
		const custom = useViewerCustomization(
			customization,
			legacyHiddenActions,
			optionsStore,
			allowExternalContent,
			googleFonts,
		);
		const { resolved: customizationResolved, hiddenActions } = custom;
		const aiEnabled = Boolean(ai) && isFeatureEnabled(customizationResolved, 'ai');
		const optionsAvailable = isDialogAvailable(customizationResolved, 'options');
		const shareAvailable = isDialogAvailable(customizationResolved, 'share');

		// ── Protected View (Trust Center) ───────────────────────────
		// Options > Trust Center > "Open presentations in Protected View" forces
		// every newly opened document read-only, mirroring PowerPoint's yellow
		// protected-view bar. `canEdit` below becomes the effective value: the
		// host's own `canEdit` prop, additionally gated by this. A per-session
		// "Enable Editing" action (the toolbar's read-only badge, wired through
		// `ViewerToolbarSection`) can drop the override without touching the
		// option itself; the next document loaded (or a manual re-check of the
		// option) puts the deck back in protected view.
		const [protectedViewOverridden, setProtectedViewOverridden] = useState(false);
		useEffect(() => {
			// A presentation the user just created comes from nowhere: there is nothing to protect from.
			setProtectedViewOverridden(content !== null && content === createdContentRef.current);
		}, [content]);
		const isProtectedView = viewerOptions.trust.openInProtectedView && !protectedViewOverridden;
		const handleEnableEditing = useCallback(() => {
			setProtectedViewOverridden(true);
		}, []);

		// ── Read-only recommendation banner (p:modifyVerifier / "Mark as Final") ──
		// Seeded on every load via `setReadOnlyRecommendation` (threaded through
		// useViewerIntegration -> useContentLifecycle -> useLoadContent, alongside
		// every other per-load setter). "Edit anyway" lifts `canEdit`'s lock,
		// exactly like the Protected View override above; "Dismiss" only hides
		// the banner.
		const readOnlyRec = useReadOnlyRecommendationState(content);

		// ── Compatibility-warning toasts ────────────────────────────
		const compatToastsState = useCompatibilityToastsState();
		// Live height of the docked notes strip, so the toast stack clears it.
		const [notesBarHeight, setNotesBarHeight] = useState(0);

		// ── Run-program notices (`ppaction://program`, running show only) ──
		const runProgramNoticesState = useRunProgramNoticesState();

		const [collaborationReadOnly, setCollaborationReadOnly] = useState(Boolean(collaboration));
		const canEdit =
			hostCanEdit &&
			isEditingAllowed(customizationResolved) &&
			!collaborationReadOnly &&
			!isProtectedView &&
			!readOnlyRec.locked;

		// ── Settings dialog ─────────────────────────────────────────
		const [isSettingsOpen, setIsSettingsOpen] = useState(false);
		const [isHeaderFooterOpen, setIsHeaderFooterOpen] = useState(false);

		// ── AutoSave toggle (title bar) ─────────────────────────────
		// The user PREFERENCE. What actually runs is `autosaveActivation` below,
		// which folds in the host's `autosave` prop (a ceiling the preference
		// cannot exceed), the file path, and edit permission.
		const [autosaveEnabled, setAutosaveEnabled] = useState(true);
		const autosaveToggleCallback = useRef(onAutosaveToggle);
		useEffect(() => {
			autosaveToggleCallback.current = onAutosaveToggle;
		}, [onAutosaveToggle]);
		const autosaveEnabledRef = useRef(autosaveEnabled);
		useEffect(() => {
			autosaveEnabledRef.current = autosaveEnabled;
		}, [autosaveEnabled]);
		const autosaveActivation = resolveAutosaveActivation({
			hostAutosave,
			userEnabled: autosaveEnabled,
			canEdit,
			filePath,
		});

		const setAutosavePreference = (isEnabled: boolean): void => {
			if (isEnabled === autosaveEnabledRef.current) return;
			autosaveEnabledRef.current = isEnabled;
			setAutosaveEnabled(isEnabled);
			onAutosaveToggle?.(isEnabled);
		};

		// ── Share dialog ────────────────────────────────────────────
		const [isShareDialogOpen, setIsShareDialogOpen] = useState(false);

		// ── AI assistant panel state lives in useAiPanelController (below,
		//    once selection state is available). ─────────────────────

		// ── Share dialog defaults (provided by host app via shareDefaults prop) ──

		// ── Reduced motion ──────────────────────────────────────────
		const { reducedMotion, toggleReducedMotion } = useReducedMotion();

		// ── Mobile / responsive detection ──────────────────────────────
		// Initialized early because `containerRef` comes from `state` below,
		// but useIsMobile also works with a viewport-width fallback before
		// the ref is attached. We re-create the hook input after state init.

		// ── All state via custom hook ─────────────────────────────────
		const state = useViewerState({
			content,
			canEdit,
			inspectorInitiallyOpen: props.inspectorInitiallyOpen,
		});
		const {
			containerRef,
			mode,
			slides,
			canvasSize,
			loading,
			error,
			activeSlideIndex,
			setActiveSlideIndex,
			selectedElementId,
			selectedElementIds,
			templateElementsBySlideId,
			activeSlide,
			selectedElement,
		} = state;
		// PowerPoint's security bar for linked pictures and media: per presentation, per viewer.
		const externalContent = useExternalContentConsent(
			content,
			allowExternalContent,
			viewerOptions,
			[slides, templateElementsBySlideId, state.tableStyleMap],
		);
		useRemoteValueToast(slides, compatToastsState.setToasts);
		const noticeStack = useSignatureNotice(state.signatures, compatToastsState);

		// ── Ribbon Display Options (one controller per viewer) ─────────
		const ribbonDisplayController = useRibbonDisplayController({
			ribbonDisplay,
			onRibbonDisplayChange,
			collapseRibbonAutomatically: viewerOptions.general.collapseRibbonAutomatically,
			quickAccessVisible: viewerOptions.quickAccess.visible,
			quickAccessAvailable: isPanelVisible(customizationResolved, 'quickAccessToolbar'),
			onQuickAccessVisibleChange: (visible) =>
				optionsStore.setValue('quickAccess', 'visible', visible),
			rootRef: containerRef,
		});

		const { deckLoading } = state;
		const chosenAuthor =
			authorName ?? collaboration?.userName ?? (viewerOptions.general.userName || undefined);
		const commentRead = useCommentReadState({
			state,
			author: chosenAuthor,
			customization: customizationResolved,
			options: viewerOptions,
		});
		replacedDeckRef.current = {
			isDirty: state.isDirty,
			newOpensAsFile: deckLoading || isProtectedView || hasNamedSaveTarget(documentView),
			discardEdits: replacedDeckRef.current.discardEdits,
			root: () => containerRef.current,
			slide: state.activeSlideIndex,
			goTo: (index) =>
				state.setActiveSlideIndex(Math.max(0, Math.min(index, state.slides.length - 1))),
			isShared: Boolean(collaboration),
		};
		// Commands that need the whole deck are left out until it has parsed.
		const { setDeckLoading } = custom;
		useLayoutEffect(() => setDeckLoading(deckLoading), [setDeckLoading, deckLoading]);

		// Host `onLoad` / `onError` (the Svelte and vanilla bindings' load notifications).
		useLoadNotifications({
			loading: loading || deckLoading,
			error,
			slideCount: slides.length,
			canvasSize,
			onLoad: (detail) => {
				deckReplacement.loaded();
				onLoad?.(detail);
			},
			onError,
		});

		// ── Recent colours ("Most Recently Used") ─────────────────────
		// Shared by every colour picker in BOTH the ribbon toolbar and the
		// inspector via context (rather than per-caller prop threading), so
		// the provider must sit above both: `ViewerToolbarSection` and
		// `ViewerMainContent` are siblings in the JSX below, and a provider
		// nested only inside the latter would leave the ribbon reading the
		// context's empty default (see `RecentColorsContext`'s doc).
		const { pushColor } = useRecentColorsSync({
			setRecentColors: state.setRecentColors,
			setPresentationProperties: state.setPresentationProperties,
		});
		const recentColorsValue = useMemo(
			() => ({ recentColors: state.recentColors, pushColor }),
			[state.recentColors, pushColor],
		);

		// ── Theme colour map ──────────────────────────────────────────
		// Same cross-branch rationale as `recentColorsValue` above: the
		// provider must sit above both `ViewerToolbarSection` (ribbon font
		// colour) and `ViewerMainContent` (inspector fill/stroke/text/table
		// colour pickers).
		const themeColorMapValue = useMemo(
			() => (state.theme?.colorScheme ? buildThemeColorMap(state.theme.colorScheme) : undefined),
			[state.theme?.colorScheme],
		);

		// ── Settings dialog (General tab) ────────────────────────────
		// A single `ViewerSettings` bag + change callback, mapped over the
		// shared `SETTING_TOGGLES` by `SettingsDialog` instead of six separate
		// prop pairs. `autoSave` reads from the same `autosaveEnabled` state
		// the title bar toggle drives, so the two stay in sync.
		const settings: ViewerSettings = useMemo(
			() => ({
				autoSave: autosaveEnabled,
				spellCheck: state.spellCheckEnabled,
				showGrid: state.showGrid,
				showRulers: state.showRulers,
				snapToGrid: state.snapToGrid,
				reducedMotion,
			}),
			[
				autosaveEnabled,
				state.spellCheckEnabled,
				state.showGrid,
				state.showRulers,
				state.snapToGrid,
				reducedMotion,
			],
		);
		const handleSettingsChange = useCallback(
			(key: keyof ViewerSettings, value: boolean) => {
				switch (key) {
					case 'autoSave':
						setAutosaveEnabled(value);
						if (value !== autosaveEnabledRef.current) {
							autosaveToggleCallback.current?.(value);
						}
						break;
					case 'spellCheck':
						state.setSpellCheckEnabled(value);
						break;
					case 'showGrid':
						state.setShowGrid(value);
						break;
					case 'showRulers':
						state.setShowRulers(value);
						break;
					case 'snapToGrid':
						state.setSnapToGrid(value);
						break;
					case 'reducedMotion':
						if (value !== reducedMotion) {
							toggleReducedMotion();
						}
						break;
					default:
						break;
				}
			},
			[state, reducedMotion, toggleReducedMotion],
		);

		// ── Legacy ViewerSettings sync ────────────────────────────────
		// `optionsStore`/`viewerOptions` are declared earlier (Protected View
		// needs them before this point). The six legacy `ViewerSettings`
		// toggles stay the source of behavior, kept in sync with the store
		// both ways below.
		const settingsRef = useRef(settings);
		settingsRef.current = settings;
		// `handleSettingsChange` depends on `state`, which is a fresh object on
		// every render, so it can never be a dependency of the options -> legacy
		// effect: that effect would then run on EVERY render and push the store's
		// (not yet updated) values back over a toggle the user just flipped. The
		// title-bar AutoSave switch was unusable for exactly that reason - it
		// flipped to off and was reset to on in the same commit (issue #131).
		const handleSettingsChangeRef = useRef(handleSettingsChange);
		handleSettingsChangeRef.current = handleSettingsChange;
		const syncingFromOptionsRef = useRef(false);
		useEffect(() => {
			// Options -> scattered legacy state (dialog edits, persisted values).
			const mapped = viewerOptionsToPreferences(viewerOptions);
			let changed = false;
			for (const key of Object.keys(mapped) as (keyof ViewerSettings)[]) {
				if (mapped[key] !== settingsRef.current[key]) {
					changed = true;
					handleSettingsChangeRef.current(key, mapped[key]);
				}
			}
			if (changed) {
				syncingFromOptionsRef.current = true;
			}
		}, [viewerOptions]);
		useEffect(() => {
			// Legacy state -> options (ribbon View toggles, title-bar autosave).
			const current = optionsStore.getOptions();
			const mapped = viewerOptionsToPreferences(current);
			const keys = Object.keys(mapped) as (keyof ViewerSettings)[];
			if (syncingFromOptionsRef.current) {
				if (keys.every((key) => mapped[key] === settings[key])) {
					syncingFromOptionsRef.current = false;
				}
				return;
			}
			let next = current;
			for (const key of keys) {
				if (mapped[key] !== settings[key]) {
					next = applyPreferenceToOptions(next, key, settings[key]);
				}
			}
			if (next !== current) {
				optionsStore.setOptions(next);
			}
		}, [settings, optionsStore]);
		const handleClearOptionsCache = useAutosaveCacheMaintenance(viewerOptions, storage, filePath);

		// ── Mobile / responsive ─────────────────────────────────────
		const mobile = useIsMobile();
		const { isMobile, isTouchDevice, isVirtualKeyboardOpen } = mobile;

		// ── Resizable panels ──────────────────────────────────────
		const resizablePanels = useResizablePanels();

		// ── Derived computed values ───────────────────────────────────
		const {
			gridSpacingPx,
			visibleSlideIndexes,
			slideSectionGroups,
			masterPseudoSlide,
			authoredRange,
		} = useDerivedSlideState({
			slides,
			sections: state.sections,
			customShows: state.customShows,
			activeCustomShowId: state.activeCustomShowId,
			presentationProperties: state.presentationProperties,
			mode,
			masterView: state,
			documentGridSpacing: state.viewProperties?.gridSpacing,
		});

		// The show that is actually playing, resolved once so presenter view's
		// next-slide preview follows the same order as the forward key.
		const activeCustomShow =
			state.customShows.find((show) => show.id === state.activeCustomShowId) ?? null;

		// ── Core hooks ────────────────────────────────────────────────
		// Returns true when a drag, resize, marquee, adjustment, or drawing
		// interaction is in progress.
		const hasActivePointerGesture = useCallback(
			() =>
				Boolean(
					state.dragStateRef.current ||
					state.resizeStateRef.current ||
					state.marqueeStateRef.current ||
					state.shapeAdjustmentDragStateRef.current ||
					state.isDrawingRef.current,
				),
			[
				state.dragStateRef,
				state.resizeStateRef,
				state.marqueeStateRef,
				state.shapeAdjustmentDragStateRef,
				state.isDrawingRef,
			],
		);
		// The history hook also defers snapshot capture until crop mode closes.
		const hasActivePointerInteraction = useCallback(
			() => hasActivePointerGesture() || Boolean(state.cropSessionRef.current),
			[hasActivePointerGesture, state.cropSessionRef],
		);

		const zoom = useZoomViewport({
			canvasSize: state.stageSize,
			selectedElements: state.selectedElements,
			fitPadding: props.fitPadding,
			maxFitScale: props.maxFitScale,
			// Nothing to select in a read-only view, so a plain drag pans instead.
			dragPans: mode === 'preview',
			activeSlideId: activeSlide?.id,
		});

		// Every local edit commit funnels through the history hook, so this is the
		// one place that has to raise the dirty flag. It feeds the status bar, the
		// host's `onDirtyChange` and `useAutosave` (which does nothing at all
		// while the document reads clean).
		const { setIsDirty } = state;
		const onChangeCallback = useRef(onChange);
		useEffect(() => {
			onChangeCallback.current = onChange;
		}, [onChange]);
		const markDocumentDirty = useCallback(() => {
			setIsDirty(true);
			onChangeCallback.current?.();
		}, [setIsDirty]);

		// Undo and redo of a theme step put the theme part back through the theme handlers, which
		// are built further down (`useViewerIntegration`).
		const restoreHistoryThemeRef = useRef<((theme: HistoryTheme) => void) | undefined>(undefined);
		// A function of the handler now, not of this render: a step is recorded after it changes.
		const masterPackageNow = () => historyPackage(handlerRef.current, state.layoutOptions);
		const history = useEditorHistory({
			slides,
			slidesRef: state.slidesRef,
			canvasSize,
			activeSlideIndex,
			templateElementsBySlideId,
			selectedElementId,
			selectedElementIds,
			editTemplateMode: state.editTemplateMode,
			headerFooter: state.headerFooter,
			loading,
			error,
			// File > Options > Advanced > "Maximum number of undos", re-read every
			// render so a mid-session change reaches the undo stack.
			maxHistoryEntries: resolveHistoryDepth(viewerOptions),
			masterViewOpen: mode === 'master',
			hasActivePointerInteraction,
			pointerCommitNonce: state.pointerCommitNonce,
			onDirty: markDocumentDirty,
			theme: state.theme,
			slideMasters: state.slideMasters,
			getMasterPackage: masterPackageNow,
			onRestoreMasterPackage: (crossed) => {
				handlerRef.current = crossed.handler;
				actionSoundHandlerRef.current = crossed.handler;
				state.setSlideMasters(crossed.slideMasters);
				state.setLayoutOptions(crossed.layoutOptions ?? []);
				const selected = clampMasterViewTarget(crossed.slideMasters, {
					masterIndex: state.activeMasterIndex,
					layoutIndex: state.activeLayoutIndex,
				});
				state.setActiveMasterIndex(selected.masterIndex);
				state.setActiveLayoutIndex(selected.layoutIndex);
			},
			onRestoreTheme: (recorded) => restoreHistoryThemeRef.current?.(recorded),
			notesMaster: state.notesMaster,
			handoutMaster: state.handoutMaster,
			setNotesMaster: state.setNotesMaster,
			setHandoutMaster: state.setHandoutMaster,
			setSlideMasters: state.setSlideMasters,
			setSlides: state.setSlides,
			setCanvasSize: state.setCanvasSize,
			setActiveSlideIndex: state.setActiveSlideIndex,
			setTemplateElementsBySlideId: state.setTemplateElementsBySlideId,
			setSelectedElementId: state.setSelectedElementId,
			setSelectedElementIds: state.setSelectedElementIds,
			showSlideSelection: state.showSlideSelection,
			setEditTemplateMode: state.setEditTemplateMode,
			setHeaderFooter: state.setHeaderFooter,
		});

		const drawRead = useRef({
			slides,
			index: activeSlideIndex,
			mode,
			canEdit: false,
			editingTemplate: false,
		});
		const drawCommit = useRef(history.commitSlides);
		const { setSelectedElementId: selectDrawElement, setSelectedElementIds: selectDrawElements } =
			state;
		useEffect(() => {
			const root = containerRef.current;
			if (!root) return;
			drawRead.current = {
				slides,
				index: activeSlideIndex,
				mode,
				canEdit,
				editingTemplate: state.editTemplateMode,
			};
			drawCommit.current = history.commitSlides;
			notifyDrawCanvas(root);
		}, [
			slides,
			activeSlideIndex,
			canEdit,
			mode,
			state.editTemplateMode,
			containerRef,
			history.commitSlides,
		]);
		useEffect(() => {
			const root = containerRef.current;
			if (!root) return;
			return attachDrawCanvas(
				root,
				createDrawCanvasPort(
					() => drawRead.current,
					() => (next, selectedId) => {
						drawCommit.current(next);
						selectDrawElement(selectedId);
						selectDrawElements(selectedId ? [selectedId] : []);
					},
				),
			);
		}, [containerRef, selectDrawElement, selectDrawElements]);

		// ── Presentation mode + annotations ───────────────────────────
		const { presentation, annotations, actionSoundHandlerRef, setExitModeHandler } =
			usePresentationSetup({
				mode,
				slides,
				templateElementsBySlideId: state.templateElementsBySlideId,
				visibleSlideIndexes,
				// The slide size and theme colours let the slide show resolve each
				// effect against the shape's real box (a Fly In from the slide edge,
				// Grow & Turn's `-#ppt_w/2`) and scheme-colour ramp stops; without
				// them every effect fell back to its preset keyframe.
				canvasSize,
				themeColorMap: themeColorMapValue,
				// File > Options > Advanced > "End with black slide". Off means the show
				// exits straight to the editor instead of raising the black end screen.
				endWithBlackSlide: viewerOptions.advanced.slideShowEndWithBlackSlide,
				// File > Options > Advanced > "Prompt to keep ink annotations when
				// exiting". Off skips the keep/discard dialog entirely.
				promptKeepInkAnnotations: viewerOptions.advanced.slideShowPromptKeepInkAnnotations,
				// File > Options > Advanced > "Show popup toolbar" while presenting.
				popupToolbarEnabled: viewerOptions.advanced.slideShowShowPopupToolbar,
				// File > Options > Advanced > "Show a mosaic effect for Pixelate
				// transitions". Off (the default) matches PowerPoint's own
				// instant-swap behaviour for `p:animEffect/@filter="pixelate"`.
				pixelateMosaicAnimation: viewerOptions.advanced.pixelateMosaicAnimation,
				activeSlideIndex,
				containerRef,
				content,
				mediaDataUrls: state.mediaDataUrls,
				linkedContent: externalContent.allowed,
				presentationProperties: state.presentationProperties,
				setMode: state.setMode,
				setActiveSlideIndex: state.setActiveSlideIndex,
				setSlides: state.setSlides,
				history,
				// PowerPoint's bare `J` during a show toggles live captions. It resolves
				// in the shared slide-show keymap; this is the state it has to reach.
				onToggleSubtitles: () =>
					state.setPresentationProperties((prev) => toggleCaptions(prev, customizationResolved)),
				customShows: state.customShows,
				activeCustomShowId: state.activeCustomShowId,
				onSetActiveCustomShowId: state.setActiveCustomShowId,
				onAddRunProgramNotice: runProgramNoticesState.addNotice,
				presenterSession,
				liveDocument,
				onPresenterSessionError: () => onError?.(t('pptx.presenter.audienceHandoffFailed')),
			});

		// The Custom Shows dialog's Show button selects a show and then starts the slide show. The
		// start must read the NEW selection, so it runs in the effect after that state commits
		// (calling it in the click handler would still see the previous show).
		const [customShowRunRequest, setCustomShowRunRequest] = useState(0);
		useEffect(() => {
			if (customShowRunRequest > 0) {
				presentation.enterPresentModeFromBeginning();
			}
			// Only a new request starts the show; `presentation` is read at that commit.
			// eslint-disable-next-line react-hooks/exhaustive-deps
		}, [customShowRunRequest]);

		// ── Touch gestures: pinch-to-zoom on canvas viewport ──────
		const hyperlinkHandlers = useRef({
			presentation,
			viewerOptions,
			onHyperlinkClick: props.onHyperlinkClick,
			t,
		});
		useEffect(() => {
			hyperlinkHandlers.current = {
				presentation,
				viewerOptions,
				onHyperlinkClick: props.onHyperlinkClick,
				t,
			};
		}, [presentation, viewerOptions, props.onHyperlinkClick, t]);
		useEffect(() => {
			const root = containerRef.current;
			if (!root) {
				return;
			}
			return attachViewerHyperlinks(root, {
				translate: (key, params) => hyperlinkHandlers.current.t(key, params),
				getState: () => ({
					slide: slides[activeSlideIndex],
					slideCount: slides.length,
					currentSlideIndex: activeSlideIndex,
					editable: canEdit && mode !== 'preview',
					presenting: mode === 'present',
				}),
				goToSlide: (index) =>
					mode === 'present'
						? hyperlinkHandlers.current.presentation.navigateToSlide(index)
						: setActiveSlideIndex(index),
				onHyperlinkClick: (link) => hyperlinkHandlers.current.onHyperlinkClick?.(link),
				confirmExternalHyperlink: (url) => {
					const { viewerOptions: currentOptions, t: translate } = hyperlinkHandlers.current;
					return (
						!shouldConfirmExternalHyperlink(currentOptions, url) ||
						confirmExternalHyperlinkDialog(url, { t: translate, host: root })
					);
				},
			});
		}, [
			containerRef,
			slides,
			activeSlideIndex,
			canEdit,
			mode,
			setActiveSlideIndex,
			loading,
			error,
		]);

		useTouchGestures({
			targetRef: zoom.canvasViewportRef,
			currentScale: zoom.scale,
			callbacks: {
				onPinchZoom: (newScale) => zoom.setScale(newScale),
				onSwipe:
					mode === 'present'
						? (direction) => presentation.movePresentationSlide(direction === 1 ? -1 : 1)
						: undefined,
			},
			enabled: isTouchDevice,
		});

		// ── Touch long-press / double-tap (issue #290) ────────────────
		// iOS Safari fires no contextmenu on a long-press and no reliable dblclick:
		// the shared installer turns both into synthetic events on the controls
		// that opt in with `data-pptx-touch-press` (the canvas, slide pane, sorter,
		// slide show and charts), so their own handlers run with the touch point.
		useEffect(() => {
			const root = containerRef.current;
			return root ? installTouchPress(root) : undefined;
		}, [containerRef, loading, error]);

		// ── Dialogs ───────────────────────────────────────────────────
		const dialogs = useViewerDialogs({
			mode,
			slides,
			activeSlide,
			activeSlideIndex,
			canvasSize,
			containerRef,
			customShows: state.customShows,
			activeCustomShowId: state.activeCustomShowId,
			setCustomShows: state.setCustomShows,
			setActiveCustomShowId: state.setActiveCustomShowId,
			setSlides: state.setSlides,
			setGuides: state.setGuides,
			setPresentationProperties: state.setPresentationProperties,
			setAccessibilityIssues: state.setAccessibilityIssues as unknown as React.Dispatch<
				React.SetStateAction<
					Array<{
						slideIndex: number;
						elementId: string;
						severity: 'error' | 'warning' | 'info';
						message: string;
					}>
				>
			>,
			setIsAccessibilityPanelOpen: state.setIsAccessibilityPanelOpen,
			setMode: state.setMode,
			setPreMasterMode: state.setPreMasterMode,
			setMasterViewTab: state.setMasterViewTab,
			setActiveMasterIndex: state.setActiveMasterIndex,
			setActiveLayoutIndex: state.setActiveLayoutIndex,
			setSelectedElementId: state.setSelectedElementId,
			setSelectedElementIds: state.setSelectedElementIds,
			preMasterMode: state.preMasterMode,
			signatures: state.signatures,
			isDirty: state.isDirty,
			history,
			embeddedFontFamilies: state.embeddedFonts.map((font) => font.name),
		});

		// ── Editor operations (element ops, canvas, insert, etc.) ─────
		// ── Clear selection on slide change, unless it was made for that slide ──
		useClearSelectionOnSlideChange(state, activeSlideIndex);

		// ── Reset canvas state when entering presentation mode ───────
		// A selection carried into present mode leaks its outline (and, with the
		// handle gating, would otherwise show resize/rotate handles) on top of the
		// slide. The edit viewport's zoom/scroll is also inherited, so a slide the
		// user had scrolled/zoomed during editing would open the presentation on a
		// sub-region instead of the whole slide. Reset all of it so presentations
		// start clean: unselected, fit-to-view, scrolled to the slide origin.
		// The editing zoom is remembered across the show: the fit-to-view reset
		// used to be permanent, so leaving Slide Show dropped the user back at
		// 100% instead of the zoom they were working at.
		const zoomBeforePresentRef = useRef<number | null>(null);
		useEffect(() => {
			if (mode !== 'present') {
				const remembered = zoomBeforePresentRef.current;
				if (remembered !== null) {
					zoomBeforePresentRef.current = null;
					zoom.setScale(remembered);
				}
				return;
			}
			zoomBeforePresentRef.current = zoom.scale;
			state.setSelectedElementId(null);
			state.setSelectedElementIds([]);
			state.setInlineEditingElementId(null);
			zoom.handleZoomToFit();
			zoom.canvasViewportRef.current?.scrollTo({ left: 0, top: 0 });
			// eslint-disable-next-line react-hooks/exhaustive-deps
		}, [mode]);

		const editorOps = useEditorOperations({
			state,
			history,
			zoom,
			mode,
			canEdit,
			slides,
			activeSlide,
			activeSlideIndex,
			selectedElement,
			selectedElementId,
			selectedElementIds,
			canvasSize,
			dialogs,
			presentation,
			// Comment/reply authorship: an explicit host `authorName` or an active
			// collaboration session's identity wins; otherwise fall back to the
			// user's own Options > General > "User name" before the generic "You".
			userName: chosenAuthor,
			onCommentWritten: commentRead.wrote,
			handlerRef: actionSoundHandlerRef,
			onNotice: compatToastsState.notify,
			// Options > Proofing > AutoCorrect, applied to committed inline-edit text.
			transformCommittedText: (text, previous) =>
				applyAutoCorrectToEdit(text, previous, viewerOptions.proofing),
			keyboard: customizationResolved.keyboard,
			customization: customizationResolved,
			optionsStore,
			listConversionScope,
		});
		// Merge Shapes + on-canvas picture crop, shared by ribbon, menu and canvas.
		const shapeFormat = useShapeFormatCommands({ state, editorOps, history, canEdit, mode });

		// A failed Save / Save As: the host's `onError`, and the save-failed notice for the user.
		const onSaveError = (saveError: unknown): void => {
			onError?.(saveFailureMessage(saveError));
			compatToastsState.setToasts(withSaveFailureToast);
		};
		const onSaveErrorRef = useRef(onSaveError);
		onSaveErrorRef.current = onSaveError;

		const externalSession = collaboration?.externalSession;
		const trackOutput = useMemo(
			() => trackCollaborationSave(cloudDocument.track, () => externalSession?.doc),
			[cloudDocument, externalSession],
		);
		// Crop mode itself is no gesture: it can stay open for as long as the user likes.
		const hasHeldEdit = (): boolean =>
			hasActivePointerGesture() ||
			state.cropDraggingRef.current ||
			Boolean(state.deckStyleHeldRef.current);
		// ── Integration (pointers, lifecycle, I/O, annotations, etc.) ─
		const {
			exportHandlers: rawExportHandlers,
			printHandlers,
			themeHandlers,
			propertyHandlers,
			showKeepAnnotationsDialog,
			handleSetMode,
			handleKeepAnnotations,
			handleDiscardAnnotations,
			handleEnterPresenterView,
			handleEnterRehearsalMode,
			autosaveStatus,
			releaseDocument,
			getChangeSources,
			adoptVersion,
			serializeSlides,
			whenDeckLoaded,
			recovery,
			isEncryptedDialogOpen,
			setIsEncryptedDialogOpen,
			handlerRef,
			hostFontFamilies,
			viewerApi,
			loadVersion,
			shownVersion,
		} = useViewerIntegration({
			transformCommittedText: (text, previous) =>
				applyAutoCorrectToEdit(text, previous, viewerOptions.proofing),
			state,
			zoom,
			history,
			presentation,
			annotations,
			actionSoundHandlerRef,
			editorOps,
			dialogs,
			gridSpacingPx,
			content,
			filePath,
			fileName,
			storage,
			cloudDocument,
			ownFileName: cloudFile || documentKey ? fileName : undefined,
			trackOutput,
			setLiveEnabled: (isEnabled) => {
				if (liveDocument.isLive()) setAutosavePreference(isEnabled);
			},
			// The host persisted the current revision: its work is in the file, so the recovery
			// copy goes unless Options > Save asks to keep the last AutoRecover version.
			discardRecoveryOnHostSave: () => {
				if (filePath && shouldDiscardAutosaveOnSuccessfulSave(viewerOptions)) {
					void deleteAutosaveSnapshot(filePath, storage, 'owned').catch(() => {
						// The host save succeeded; recovery cleanup is best-effort here.
					});
				}
			},
			onSaveError,
			autosaveEnabled: autosaveActivation.active,
			autosaveAllowed: hostAutosave !== false,
			sharedSession: Boolean(collaboration),
			// Host prop first (an explicit policy), else File > Options > Save >
			// "Save AutoRecover information every N minutes", else the shared 120s.
			autosaveIntervalMs: resolveAutosaveIntervalMs({
				hostIntervalMs: hostAutosaveIntervalMs,
				optionsIntervalSeconds: resolveAutosaveIntervalSeconds(viewerOptions),
			}),
			// The model keeps the deck's linked addresses; what is fetched is this viewer's choice,
			// made where the deck is drawn (`LinkedContentContext`), so Enable Content only redraws.
			allowExternalImages: true,
			initialSlide,
			earlyOpen: {
				allowed: () => !collaboration,
				isBusy: hasHeldEdit,
				incomplete: (message) => onError?.(message),
				onPartialLoad: (state) => onPartialLoad?.(state),
			},
			// Host `googleFonts` first, else Trust Center > "Download fonts"; read per render, so the
			// managed webfont link follows the option and the next load never sees a stale value.
			googleFonts: resolveEffectiveGoogleFonts(googleFonts, viewerOptions),
			limits,
			fonts,
			setReadOnlyRecommendation: readOnlyRec.setRecommendation,
			setModifyVerifier: readOnlyRec.setModifyVerifier,
			setCompatToasts: compatToastsState.setToasts,
			canEdit,
			promptKeepInkAnnotations: viewerOptions.advanced.slideShowPromptKeepInkAnnotations,
			// File > Options > Advanced > "Image Size and Quality" (do-not-compress /
			// default resolution), resolved to a raster-scale multiplier for
			// PNG/PDF export and copy-slide-as-image. Multiplied against the
			// pre-existing 2x baseline (not used outright) so the default "High
			// fidelity" preset (raw multiplier 1) keeps today's export quality
			// instead of silently downgrading it; the explicit ppi presets still
			// scale proportionally from that baseline. Mirrors the other bindings.
			imageExportScale: 2 * resolveImageResolutionScale(viewerOptions),
			// GIF/video export's shared `resolveExportCaptureDecision` derives its
			// own baseline from this raw multiplier instead of reusing
			// `imageExportScale` outright; see `useExportMediaHandlers.ts`.
			imageResolutionScale: resolveImageResolutionScale(viewerOptions),
			pdfExportSettings: resolvePdfExportSettings(viewerOptions),
			onPdfExportReport,
			mode,
			slides,
			activeSlide,
			activeSlideIndex,
			canvasSize,
			loading,
			error,
			ref,
			setContent,
			restoreVersion,
			onContentChange,
			onDirtyChange,
			onActiveSlideChange,
			onModeChange,
			onZoomChange,
			onSelectionChange,
			onSlideCountChange,
			onAutosave,
			onAutosaveStatus,
			onAutosaveRecovery,
			onPropertiesChange,
			onNotesUpdate,
			onPresentationChange,
			customizationApi: custom.api,
			customization: customizationResolved,
		});
		const displaySlides = usePackageBackedSlides(
			slides,
			collaboration?.externalSession && collaboration.packageBackedMedia && !loading && !error
				? handlerRef.current
				: null,
		);
		restoreHistoryThemeRef.current = (recorded) =>
			void themeHandlers.handleRestoreHistoryTheme(recorded);
		// The ribbon's font pickers offer the host `fonts` first, then this session's custom fonts;
		// File > Options > Fonts keeps listing only the latter (what the user added).
		const pickerFontFamilies = useMemo(
			() => mergeHostFontFamilies(hostFontFamilies, customFontFamilies),
			[hostFontFamilies, customFontFamilies],
		);

		// ── Deck view preferences (grid/snap/guides) load-seed + write-back ──
		// Seeds `state.snapToGrid`/`snapToShape`/`showGuides` from the deck's own
		// `ppt/viewProps.xml` once per deck that comes on screen (`shownVersion`), and writes
		// a View-ribbon toggle back into `state.viewProperties` so a save
		// round-trips it (see `useSerialize`'s `viewProperties` save option).
		// ── Ribbon style galleries + group/control customisation ──────
		const slidePackageClipboardRef = useRef<SlidePackageClipboard | null>(null);
		const slidePackageHost = {
			getCollaborationDoc: () => externalSession?.doc,
			getSnapshot: () =>
				handlerRef.current
					? {
							handler: handlerRef.current,
							slides: state.slides,
							templateElementsBySlideId: state.templateElementsBySlideId,
							allowExternalImages: resolveAllowExternalContent(allowExternalContent, viewerOptions),
							editable: canEdit,
							tableStyles: tableStyleSaveOptions({
								tableStyleMap: state.tableStyleMap,
								tableStylesDefaultId: state.tableStylesDefaultId,
								tableStylesToDelete: state.tableStylesToDelete,
							}),
						}
					: null,
			notify: compatToastsState.notify,
			commit: (result: import('ooxml-ui/pptx').SlidePackageClipboardPaste) => {
				const pastedMasters = result.data.slideMasters ?? [];
				const pasted = historyPackage(result.handler, result.data.layoutOptions ?? []);
				history.commitSlides(result.slides, undefined, undefined, pastedMasters, pasted);
				handlerRef.current = result.handler;
				actionSoundHandlerRef.current = result.handler;
				state.setTemplateElementsBySlideId(result.templateElementsBySlideId);
				state.setSlideMasters(pastedMasters);
				state.setLayoutOptions(result.data.layoutOptions ?? []);
				state.setThemeOptions(result.data.themeOptions ?? []);
				state.setModernCommentAuthors(result.data.modernCommentAuthors ?? []);
				if (result.tableStyles) {
					state.setTableStyleMap(result.tableStyles.tableStyleMap);
					state.setTableStylesToDelete(result.tableStyles.tableStylesToDelete);
				}
				if (result.embeddedFonts) state.setEmbeddedFonts(result.embeddedFonts);
				for (const [path, url] of result.mediaUrls) {
					state.mediaDataUrls.set(path, url);
				}
				state.setActiveSlideIndex(result.insertAt);
				history.markDirty();
			},
		};
		if (!slidePackageClipboardRef.current) {
			slidePackageClipboardRef.current = createSlidePackageClipboard(slidePackageHost);
		}
		slidePackageClipboardRef.current.updateHost(slidePackageHost);
		useEffect(() => () => slidePackageClipboardRef.current?.dispose(), []);
		// Design galleries: hover preview over the live slides (no undo step, not dirty) and the
		// effect/background commits. The slide a "selected slides" pick lands on is the active one.
		const isDeckStyleHeld = useCallback(
			() => state.deckStyleHeldRef.current !== undefined,
			[state.deckStyleHeldRef],
		);
		const setRoomSlides = useRoomSlidesSetter(state.setSlides, state.deckStyleHeldRef);
		const updateRoomTemplates = useRoomTemplateSetter(
			state.setTemplateElementsBySlideId,
			state.deckStyleHeldRef,
		);
		const galleryDeckStyle = useDeckStyleHost({
			slides,
			templateElementsBySlideId,
			theme: state.theme,
			themeColorMap: themeColorMapValue,
			handlerRef,
			selectedSlideIds: slides[activeSlideIndex] ? [slides[activeSlideIndex].id] : [],
			setSlides: state.setSlides,
			setTemplateElementsBySlideId: state.setTemplateElementsBySlideId,
			setTheme: state.setTheme,
			heldDeckRef: state.deckStyleHeldRef,
			holdTracking: history.holdTracking,
			bumpHistory: () => state.setPointerCommitNonce((n) => n + 1),
			markDirty: history.markDirty,
		});
		const smartArtLayoutSwitch = useSmartArtLayoutSwitch({
			root: () => containerRef.current,
			translate: (key) => t(key),
			slide: () => {
				// The logical deck: ahead of the rendered one while an edit waits for its render.
				const slide = state.slidesRef.current[activeSlideIndex];
				return slide && canEdit && (mode === 'edit' || mode === 'master')
					? {
							id: mode === 'master' ? 'master' : slide.id,
							elements:
								mode === 'master'
									? editorOps.ops.activeElements
									: [...slide.elements, ...(templateElementsBySlideId[slide.id] ?? [])],
						}
					: undefined;
			},
			themeColorMap: () => themeColorMapValue,
			endPreview: () => galleryDeckStyle.endPreview(),
			commit: editorOps.ops.updateElementById,
			history,
		});
		const designer = useDesigner({
			view: {
				slide: activeSlide,
				templates: activeSlide && templateElementsBySlideId[activeSlide.id],
				slideCount: slides.length,
				canvasSize,
				themeColorMap: themeColorMapValue,
				canEdit: canEdit && mode === 'edit' && !state.editTemplateMode,
			},
			rootRef: containerRef,
			options: customizationResolved.designer,
			locale: displayLanguage,
			translate: t,
			ops: editorOps.ops,
			markDirty: history.markDirty,
			panes: [
				[state.isInspectorPaneOpen, state.setIsInspectorPaneOpen],
				[state.isSelectionPaneOpen, state.setIsSelectionPaneOpen],
			],
		});
		const rehearseWithCoach = useCoach({
			live: liveDocument,
			rootRef: containerRef,
			slides,
			startShow: presentation.enterPresentModeFromBeginning,
			options: customizationResolved.coach,
			locale: displayLanguage,
			translate: t,
		});
		const recordNarration = useNarration({
			live: liveDocument,
			rootRef: containerRef,
			slides,
			canvasSize,
			canEdit: canEdit && isFeatureEnabled(customizationResolved, 'recordNarration'),
			startShow: (from) =>
				from === 'beginning'
					? presentation.enterPresentModeFromBeginning()
					: presentation.enterPresentMode(),
			commitSlides: (next) => {
				history.markDirty();
				state.setSlides(next);
			},
			locale: displayLanguage,
			translate: t,
		});
		const ribbonGalleries = useRibbonGalleryCommands({
			deckStyle: galleryDeckStyle,
			recentColors: state.recentColors,
			rememberColor: pushColor,
			activeSlide: slides[activeSlideIndex] ?? null,
			selectedElement,
			theme: state.theme,
			themeColorMap: themeColorMapValue,
			handlerRef,
			editable: canEdit && (mode === 'edit' || mode === 'master'),
			tableEditorState: state.tableEditorState,
			viewRootRef: containerRef,
			selectTableCells: (next) => state.setTableEditorState(next),
			selectedElements: state.selectedElements,
			updateElementsById: editorOps.ops.updateElementsById,
			updateElementById: editorOps.ops.updateElementById,
			switchSmartArtLayout: smartArtLayoutSwitch.switchTo,
			insertElement: editorOps.insertHandlers.addElement,
			replaceElement: (elementId, elements) => {
				const index = editorOps.ops.activeElements.findIndex((el) => el.id === elementId);
				if (index < 0) {
					return;
				}
				editorOps.ops.updateActiveElements((prev) => {
					const idx = prev.findIndex((el) => el.id === elementId);
					if (idx < 0) {
						return prev;
					}
					return [...prev.slice(0, idx), ...elements, ...prev.slice(idx + 1)];
				});
				state.setSelectedElementIds(elements.map((el) => el.id));
				history.markDirty();
			},
			onCommand: (command) => {
				if (command === 'smartArtTextPane') {
					state.setIsInspectorPaneOpen((open) => !open);
				}
			},
			updateThemeColorScheme: themeHandlers.handleUpdateThemeColorScheme,
			updateThemeFontScheme: themeHandlers.handleUpdateThemeFontScheme,
			applyThemeData: themeHandlers.handleApplyThemeData,
		});
		const chartFormat = useChartFormatCommands({
			selectedElement,
			editable: canEdit && (mode === 'edit' || mode === 'master'),
			updateElementById: editorOps.ops.updateElementById,
		});
		const ribbonScope = useRibbonScopeToken();

		const viewPreferencesSync = useViewPreferencesSync({
			shownVersion,
			viewProperties: state.viewProperties,
			setViewProperties: state.setViewProperties,
			snapToGrid: state.snapToGrid,
			setSnapToGrid: state.setSnapToGrid,
			snapToShape: state.snapToShape,
			setSnapToShape: state.setSnapToShape,
			showGuides: state.showGuides,
			setShowGuides: state.setShowGuides,
		});

		// Options > Accessibility > "feedback with sound", and Options > Save >
		// "keep the last AutoRecover version": once a `.pptx` Save/Save-As
		// actually lands, play the completion cue and, unless the user asked to
		// keep it, discard the crash-recovery snapshot for this file (the real
		// file on disk already has the work).
		// Read at the moment a save starts and when it lands, so they must be this render's.
		const changeSourcesRef = useRef(getChangeSources);
		changeSourcesRef.current = getChangeSources;
		const markSavedRef = useRef(history.markSaved);
		markSavedRef.current = history.markSaved;
		const liveView = useLiveDocument({
			controller: liveDocument,
			hostRef: liveHostRef,
			view: {
				storage: viewerStorage,
				fileName,
				isNew: documentView.newDocument !== undefined,
				isShared: Boolean(collaboration),
				isProtected: Boolean(dialogs.presentationPassword),
				canEdit,
				isEnabled: autosaveEnabled,
			},
			state,
			history,
			handlerRef,
			adoptVersion,
			getChangeSources,
			serialize: serializeSlides,
			saved: () => {
				history.markSaved();
				setIsDirty(false);
				if (filePath && shouldDiscardAutosaveOnSuccessfulSave(viewerOptions)) {
					void deleteAutosaveSnapshot(filePath, storage, 'owned').catch(() => {
						// Saving succeeded; recovery cleanup is best-effort here.
					});
				}
			},
			isBusy: () =>
				presentation.rehearsing || Boolean(state.cropSessionRef.current) || hasHeldEdit(),
			options: optionsStore,
			presentation,
			limits,
			documents: cloudDocument,
			readOnly: readOnlyRec,
			translate: t,
			notify: compatToastsState.notify,
			onLiveStatus,
		});
		const exportHandlers = useMemo(() => {
			const afterSuccessfulSave = (format: PptxSaveFormat): void => {
				playFeedbackSound(viewerOptions);
				if (format === 'pptx' && filePath && shouldDiscardAutosaveOnSuccessfulSave(viewerOptions)) {
					void deleteAutosaveSnapshot(filePath, storage, 'owned').catch(() => {
						// Saving succeeded; recovery cleanup is best-effort here.
					});
				}
			};
			const handleSaveAsFormat = async (
				format: PptxSaveFormat,
				reason: DocumentSaveReason = 'saveAs',
			): Promise<boolean> => {
				const deck = deckReplacement.saveStarted();
				try {
					await whenDeckLoaded();
				} catch (loadError) {
					onSaveErrorRef.current(loadError);
					return false;
				}
				if (!deck.isOpen()) return false;
				const revision = savedPresentationRevision(changeSourcesRef.current());
				// A failed save (or host storage rejection) must not discard the recovery copy, and
				// leaves the document unsaved. So does an edit while the save was in flight.
				const isSaved = await rawExportHandlers.handleSaveAsFormat(format, reason, {
					deck,
					isEdited: () => !isCleanAfterSave(revision, changeSourcesRef.current()),
					saved: () => {
						markSavedRef.current();
						setIsDirty(false);
						afterSuccessfulSave(format);
					},
				});
				return isSaved !== false;
			};
			return {
				...rawExportHandlers,
				handleSaveAsFormat,
				handleSave: () => void handleSaveAsFormat('pptx', 'save'),
				handleSaveAsPptx: () => void handleSaveAsFormat('pptx'),
				handleSaveAsPpsx: () => void handleSaveAsFormat('ppsx'),
				handleSaveAsPptm: () => void handleSaveAsFormat('pptm'),
			};
		}, [
			rawExportHandlers,
			viewerOptions,
			filePath,
			storage,
			setIsDirty,
			whenDeckLoaded,
			deckReplacement,
		]);

		// Route keyboard/end-of-show exits (Escape, the timed advance past the
		// last slide) through the same keep/discard-ink-annotations dialog as the
		// toolbar's exit button, rather than the two paths silently diverging.
		setExitModeHandler(handleSetMode, showKeepAnnotationsDialog);

		// ── Layout switching (Home > Layout) ────────────────────────
		// Backs the Layout dropdown's entries, which re-map the active slide onto
		// another of its master's layouts.
		const handleTemplateElementsChanged = useCallback(
			(slideId: string, elements: PptxElement[]) => {
				state.setTemplateElementsBySlideId((prev) => ({ ...prev, [slideId]: elements }));
			},
			[state],
		);
		const layoutSwitching = useLayoutSwitching({
			handler: handlerRef.current,
			slides,
			activeSlideIndex,
			ops: editorOps.ops,
			history,
			onTemplateElementsChanged: handleTemplateElementsChanged,
		});

		// ── Slide Master view sidebar CRUD ────────────────────────────
		const masterViewCrud = useMasterViewCrud({
			handlerRef,
			slides,
			slideMasters: state.slideMasters,
			target: {
				tab: state.masterViewTab,
				masterIndex: state.activeMasterIndex,
				layoutIndex: state.activeLayoutIndex,
			},
			setSlideMasters: state.setSlideMasters,
			setLayoutOptions: state.setLayoutOptions,
			setActiveMasterIndex: state.setActiveMasterIndex,
			setActiveLayoutIndex: state.setActiveLayoutIndex,
			markDirty: history.markDirty,
			recordCommand: history.recordMasterCommand,
			pushToast: (toast) => compatToastsState.setToasts((prev) => [...prev, toast]),
		});

		// ── AI assistant bridge ─────────────────────────────────────
		// Built unconditionally (cheap, type-only SDK deps) but only consumed
		// when the host passes the `ai` prop. Its three write choke points route
		// through the editor-history layer so AI edits are a single Ctrl+Z.
		const applyAiTheme = useCallback(
			(updates: Partial<PptxTheme>, previous: PptxTheme | undefined) => {
				if (updates.colorScheme) {
					void themeHandlers.handleUpdateThemeColorScheme(
						updates.colorScheme,
						previous?.colorScheme,
					);
				}
				if (updates.fontScheme) {
					void themeHandlers.handleUpdateThemeFontScheme(updates.fontScheme, previous?.fontScheme);
				}
				if (updates.name) {
					void themeHandlers.handleUpdateThemeName(updates.name);
				}
			},
			[themeHandlers],
		);
		const aiPanel = useAiPanelController({
			activeSlideIndex,
			selectedElementId,
			selectedElementIds,
			selectedElement,
		});
		// The deck load: each deck that came on screen, File > New and each room join that
		// replaced the slides. Not the end of a load that opened early, for notes typed meanwhile
		// belong to the same deck.
		const [deckReplacements, countDeckReplacement] = useReducer((count: number) => count + 1, 0);
		const deckLoad = shownVersion + deckReplacements;
		// File > New swaps the slides: the last edits go to the old document's recovery copy, then
		// its file, name and key are let go, so no later Save or autosave reaches them.
		replacedDeckRef.current.discardEdits = () => releaseDocument(true);
		replacementHostRef.current.refusesNew = () => {
			// The new slides would replace those of everyone in the session.
			if (!collaboration) return false;
			compatToastsState.setToasts((toasts) => [
				NEW_WHILE_SHARED_TOAST,
				...toasts.filter(({ id }) => id !== NEW_WHILE_SHARED_TOAST.id),
			]);
			return true;
		};
		const beginNewPresentation = (): void => {
			releaseDocument();
			startNewDocument();
			countDeckReplacement();
		};
		const aiBridge = useAiBridge({
			slides,
			activeSlideIndex,
			canvasSize,
			theme: state.theme,
			fileName,
			selectedElementId,
			selectedElementIds,
			pinnedFocus: aiPanel.pinnedFocus,
			pickedFocus: aiPanel.pickTargets.length > 0 ? aiPanel.pickTargets : null,
			handlerRef,
			deckLoad,
			sections: state.sections,
			customShows: state.customShows,
			setCustomShows: state.setCustomShows,
			presentationProperties: state.presentationProperties,
			customProperties: state.customProperties,
			coreProperties: state.coreProperties,
			appProperties: state.appProperties,
			viewProperties: state.viewProperties,
			tableStyleMap: state.tableStyleMap,
			tableStylesDefaultId: state.tableStylesDefaultId,
			tagCollections: state.tagCollections,
			setCanvasSize: state.setCanvasSize,
			setSections: state.setSections,
			setPresentationProperties: state.setPresentationProperties,
			setCustomProperties: state.setCustomProperties,
			setCoreProperties: (properties) => {
				state.setCoreProperties(properties);
				if (properties) {
					onPropertiesChange?.(properties);
				}
			},
			setAppProperties: state.setAppProperties,
			setViewProperties: state.setViewProperties,
			setTableStyleMap: state.setTableStyleMap,
			setTableStylesDefaultId: state.setTableStylesDefaultId,
			setTagCollections: state.setTagCollections,
			setSlides: state.setSlides,
			setActiveSlideIndex: state.setActiveSlideIndex,
			applySelection: editorOps.ops.applySelection,
			recordSlidesStep: history.recordSlidesCommit,
			markDirty: history.markDirty,
			applyThemeUpdates: applyAiTheme,
		});

		// On mobile, the slides pane is hidden by default (shown as overlay via
		// separate mobile UI). On tablet+, it follows the existing isNarrowViewport logic.
		const showSlidesPane =
			mode === 'edit' &&
			!isMobile &&
			!dialogs.isNarrowViewport &&
			state.isSlidesPaneOpen &&
			rootOptions.showThumbnails &&
			isPanelVisible(customizationResolved, 'slidesPane');
		const showMasterPane = mode === 'master' && !isMobile && state.isSlidesPaneOpen;

		// ── Add-ins status (File > Options > Add-ins) ────────────────
		// Real availability signals rather than the shared catalog's `active:
		// true` fallback for everything: SmartArt 3D reflects the same
		// host-opt-in + Advanced > "Disable 3D rendering" gate the SmartArt3D
		// scene itself reads, collaboration reflects whether the host actually
		// configured a room for this session, and locales reflects whether more
		// than the built-in English pack is registered. The EMF/MTX converters
		// and the 3D model renderer have no runtime on/off signal to read (they
		// are always-on infrastructure), so they keep the catalog default.
		const addinStatus: ViewerAddinStatus = {
			smartArt3d: smartArt3D && !viewerOptions.advanced.disable3DRendering,
			collaboration: Boolean(collaboration),
			locales: resolvedLocales.length > 1,
		};

		// What every host region renderer receives besides its own fields. The
		// selection is keyed by value so a re-render alone is not a context change.
		const selectionKey = state.effectiveSelectedIds.join('\u0000');
		const regionBase = useMemo<ViewerRegionBase>(
			() => ({
				viewer: viewerApi,
				mode,
				canEdit,
				activeSlideIndex,
				slideCount: slides.length,
				selectedElementIds: [...state.effectiveSelectedIds],
				locale: localeCode,
			}),
			// oxlint-disable-next-line react-hooks/exhaustive-deps -- selectionKey stands for the ids
			[viewerApi, mode, canEdit, activeSlideIndex, slides.length, selectionKey, localeCode],
		);

		// ── JSX ───────────────────────────────────────────────────────
		// An audience display carries the shared audience class and attribute so a
		// host can style the mirror (issue #1138); the role is fixed per tab.
		const showChrome = slideShowChrome();
		const viewerContent = (
			<div
				style={themeStyle}
				data-pptx-viewer=''
				data-pptx-theme-root
				data-office-language={displayLanguage}
				data-pptx-editor-chrome=''
				{...{ [RIBBON_SCOPE_ATTR]: ribbonScope }}
				{...showChrome.rootAttributes}
				aria-busy={loading}
				className={cn(
					'h-full w-full bg-background text-foreground relative',
					showChrome.rootClass,
					...resolveOptionRootClasses(viewerOptions, 'pptx'),
				)}
			>
				<EditorChromeStyle />
				<RibbonCustomizationStyle resolved={customizationResolved} scope={ribbonScope} />
				{/* Inner measured container: only layout content (toolbar, canvas,
				    bottom panels) lives here. Fixed-position dialogs/overlays are
				    rendered as siblings below to prevent their mount/unmount from
				    triggering ResizeObserver layout recalculations that can flip the
				    desktop/mobile breakpoint. */}
				<div
					ref={containerRef}
					// oxlint-disable-next-line no-noninteractive-tabindex
					tabIndex={0}
					className='h-full w-full flex flex-col overflow-hidden outline-none'
					// A running show never scrolls sideways: `clip` is not a scroll container, so
					// focusing a show control cannot shift the stage and its chrome off screen.
					style={mode === 'present' ? { overflow: 'clip' } : undefined}
				>
					{/* Loading/error render AS CHILDREN of this measured container
					    rather than replacing the component's whole return value. A
					    content reload (restoring a version, opening a new file) flips
					    `loading` back to true after the initial mount; early-returning
					    out of the container here would unmount `containerRef` itself,
					    which permanently disconnects the ResizeObserver-driven
					    mobile/desktop breakpoint (same class of bug as the
					    CollaborationProvider case documented below). */}
					{loading ? (
						<LoadingState fontProgress={state.fontProgress} />
					) : error ? (
						<ErrorState error={error} />
					) : (
						<ThemeColorMapProvider value={themeColorMapValue}>
							<FormatPaneContext.Provider value={state.formatPane}>
								<RecentColorsProvider value={recentColorsValue}>
									{mode !== 'present' && rootOptions.showToolbar && (
										<ViewerToolbarSection
											loadPicture={(path) =>
												handlerRef.current?.getImageData(path) ?? Promise.resolve(undefined)
											}
											loadPicturePart={(path) =>
												handlerRef.current?.getMediaArrayBuffer(path) ?? Promise.resolve(undefined)
											}
											mode={mode}
											onNewPresentation={beginNewPresentation}
											onOpenNewPresentation={handleNewPresentation}
											onImportSlides={(source, indexes, options) =>
												slidePackageClipboardRef.current!.importSlides(
													activeSlideIndex + 1,
													source,
													indexes,
													options,
												)
											}
											canEdit={canEdit}
											state={state}
											selectedElement={selectedElement}
											activeSlide={activeSlide}
											activeSlideIndex={activeSlideIndex}
											zoom={zoom}
											history={history}
											findReplace={editorOps.findReplace}
											manipulation={editorOps.manipulation}
											insertHandlers={editorOps.insertHandlers}
											exportHandlers={exportHandlers}
											printHandlers={printHandlers}
											propertyHandlers={propertyHandlers}
											dialogs={dialogs}
											slideOps={editorOps.slideOps}
											sectionOps={editorOps.sectionOps}
											onApplyLayout={(path) => void layoutSwitching.applyLayout(path)}
											loadLayoutPreviews={layoutSwitching.loadLayoutPreviews}
											customFontFamilies={pickerFontFamilies}
											ops={editorOps.ops}
											onSetMode={handleSetMode}
											onPresentFromBeginning={presentation.enterPresentModeFromBeginning}
											onEnterPresenterView={handleEnterPresenterView}
											onEnterRehearsalMode={handleEnterRehearsalMode}
											onOpenSettings={optionsAvailable ? () => setIsSettingsOpen(true) : undefined}
											onOpenHeaderFooter={() => setIsHeaderFooterOpen(true)}
											onOpenShareDialog={() => setIsShareDialogOpen(true)}
											onOpenFile={handleOpenFile}
											onOpenRecentFile={handleOpenRecentFile}
											fileName={fileName}
											autosaveStatus={autosaveStatus}
											autosaveEnabled={autosaveActivation.active}
											autosaveToggleAvailable={autosaveActivation.toggleAvailable}
											live={liveView}
											onToggleAutosave={() => {
												// Inert when the host passed `autosave={false}`: a preference
												// cannot exceed the policy, so the switch must not move. Live
												// changes are not recovery: their switch always works.
												if (liveView || autosaveActivation.toggleAvailable) {
													setAutosavePreference(!autosaveEnabled);
												}
											}}
											hiddenActions={hiddenActions}
											recentPresentationsCount={viewerOptions.advanced.recentPresentationsCount}
											aiEnabled={aiEnabled}
											isAiPanelOpen={aiPanel.isOpen}
											onToggleAiPanel={aiPanel.toggle}
											isProtectedView={isProtectedView}
											onEnableEditing={
												hostCanEdit && isEditingAllowed(customizationResolved)
													? handleEnableEditing
													: undefined
											}
											ribbonDisplay={ribbonDisplayController}
											onSetSnapToGrid={viewPreferencesSync.handleSetSnapToGrid}
											onSetSnapToShape={viewPreferencesSync.handleSetSnapToShape}
											onSetShowGuides={viewPreferencesSync.handleSetShowGuides}
										/>
									)}

									{mode !== 'present' && rootOptions.showToolbar && readOnlyRec.bannerVisible && (
										<ReadOnlyBanner
											recommendation={readOnlyRec.recommendation}
											onEditAnyway={readOnlyRec.editAnyway}
											onDismiss={readOnlyRec.dismiss}
											passwordPromptOpen={readOnlyRec.passwordPromptOpen}
											passwordError={readOnlyRec.passwordError}
											checkingPassword={readOnlyRec.checkingPassword}
											onSubmitPassword={readOnlyRec.submitPassword}
											onCancelPassword={readOnlyRec.cancelPasswordPrompt}
										/>
									)}

									{mode !== 'present' && externalContent.barVisible && (
										<ExternalContentBar
											onEnable={externalContent.enable}
											onClose={externalContent.close}
										/>
									)}

									<ViewerMainContent
										mode={mode}
										canEdit={canEdit}
										slides={slides}
										displaySlides={displaySlides}
										activeSlide={activeSlide}
										onApplyLayout={(path) => void layoutSwitching.applyLayout(path)}
										loadLayoutPreviews={layoutSwitching.loadLayoutPreviews}
										presentationOverlay={
											// `ppaction://program` ("Run program") notices. Rendered INSIDE
											// the show stage, not beside the viewer: the fullscreen element
											// is the viewer's inner container (the top layer), so anything
											// mounted outside it is neither painted nor hit-testable while
											// a real fullscreen show runs, whatever its z-index. Caught by
											// e2e/run-program-notice.spec.ts (the Copy button was visible
											// yet every click reached the stage).
											<RunProgramNotices
												notices={runProgramNoticesState.notices}
												onDismiss={runProgramNoticesState.dismiss}
											/>
										}
										masterPseudoSlide={masterPseudoSlide}
										activeSlideIndex={activeSlideIndex}
										canvasSize={canvasSize}
										gridSpacingPx={gridSpacingPx}
										slideSectionGroups={slideSectionGroups}
										showSlidesPane={showSlidesPane}
										showMasterPane={showMasterPane}
										selectedElement={selectedElement}
										state={state}
										editorOps={editorOps}
										dialogs={dialogs}
										presentation={presentation}
										annotations={annotations}
										propertyHandlers={propertyHandlers}
										themeHandlers={themeHandlers}
										history={history}
										comments={editorOps.comments}
										masterViewCrud={masterViewCrud}
										zoom={zoom}
										isMobile={isMobile}
										isTouchDevice={isTouchDevice}
										onEndPresentation={() => handleSetMode('edit')}
										leftPanelWidth={isMobile ? undefined : resizablePanels.leftWidth}
										onResizeLeft={isMobile ? undefined : resizablePanels.onResizeLeft}
										rightPanelWidth={isMobile ? undefined : resizablePanels.rightWidth}
										onResizeRight={isMobile ? undefined : resizablePanels.onResizeRight}
										hiddenActions={hiddenActions}
										aiConfig={aiEnabled ? ai : undefined}
										aiBridge={aiEnabled ? aiBridge : undefined}
										aiPanel={aiEnabled ? aiPanel : undefined}
									/>

									{/* Keep the bottom panels mounted while the notes panel is expanded:
				    focusing the notes textbox opens the virtual keyboard, and
				    unmounting on `isVirtualKeyboardOpen` would yank the textbox the
				    user just tapped out from under them. When notes is collapsed we
				    still hide the strip on keyboard-open to free room for canvas
				    inline editing. */}
									{mode !== 'present' &&
										(!isVirtualKeyboardOpen || !state.isSlideNotesCollapsed) && (
											<ViewerBottomPanels
												activeSlide={activeSlide}
												deckLoad={deckLoad}
												allSlides={slides}
												isSlideNotesCollapsed={state.isSlideNotesCollapsed}
												canEdit={canEdit}
												slideCount={slides.length}
												activeSlideIndex={activeSlideIndex}
												isDirty={state.isDirty}
												autosaveStatus={autosaveStatus}
												saveProgress={saveProgressState}
												fontProgress={state.fontProgress}
												onToggleNotes={() => state.setIsSlideNotesCollapsed((p) => !p)}
												onUpdateNotes={propertyHandlers.handleUpdateNotes}
												collaborationSlot={
													collaboration && shareAvailable ? <CollaborationStatusStrip /> : undefined
												}
												notesPanelHeight={isMobile ? undefined : resizablePanels.bottomHeight}
												onResizeBottom={isMobile ? undefined : resizablePanels.onResizeBottom}
												scale={zoom.scale}
												onZoomIn={zoom.handleZoomIn}
												onZoomOut={zoom.handleZoomOut}
												onZoomToFit={zoom.handleZoomToFit}
												mode={mode}
												onSetMode={handleSetMode}
												onToggleSlideSorter={() => state.setShowSlideSorter((p) => !p)}
												hideStatusBar={isMobile || !rootOptions.showToolbar}
												hiddenActions={hiddenActions}
												notesStyle={state.notesMaster?.notesStyle}
												onNotesHeightChange={setNotesBarHeight}
											/>
										)}

									{mode !== 'present' && isMobile && rootOptions.showToolbar && (
										<MobileChromeOverlay
											state={state}
											editorOps={editorOps}
											presentation={presentation}
											slides={slides}
											activeSlideIndex={activeSlideIndex}
											canvasSize={canvasSize}
											slideSectionGroups={slideSectionGroups}
											canEdit={canEdit}
											commentCount={activeSlide?.comments?.length ?? 0}
										/>
									)}
								</RecentColorsProvider>
							</FormatPaneContext.Provider>
						</ThemeColorMapProvider>
					)}
				</div>

				{/* Positioned against the OUTER viewer-root div (same containing
				    block the dialogs below use), not the measured container above:
				    that container's own bottom edge sits behind the status bar, so a
				    toast anchored to IT covered the "Slide show" button.
				    `rightInset` clears the right-docked format/inspector or AI chat
				    panel: the outer div spans the full chrome width, so without it
				    the stack's `right: 12px` renders UNDER that panel's own content
				    (it visually overlapped the Properties panel's "Presentation"
				    section) instead of floating clear of it over the canvas. */}
				{mode !== 'present' && rootOptions.showCompatibilityToasts && (
					<CompatibilityToasts
						toasts={noticeStack.toasts}
						onDismiss={noticeStack.dismiss}
						onDismissAll={noticeStack.dismissAll}
						rightInset={
							!isMobile && (state.isInspectorPaneOpen || aiPanel.isOpen)
								? resizablePanels.rightWidth
								: 0
						}
						bottomInset={notesBarHeight}
					/>
				)}

				{/* Fixed-position dialogs and overlays: rendered outside the measured
				    container so their mount/unmount cannot trigger ResizeObserver
				    callbacks that flip the desktop/mobile breakpoint. */}
				<ViewerDialogGroup
					dialogs={dialogs}
					insertHandlers={editorOps.insertHandlers}
					exportHandlers={exportHandlers}
					printHandlers={printHandlers}
					propertyHandlers={propertyHandlers}
					annotations={annotations}
					slides={slides}
					activeSlideIndex={activeSlideIndex}
					canvasSize={canvasSize}
					filePath={filePath}
					storage={storage}
					coreProperties={state.coreProperties}
					customProperties={state.customProperties}
					appProperties={state.appProperties}
					embeddedFonts={state.embeddedFonts}
					signatures={state.signatures}
					presentationProperties={state.presentationProperties}
					customShows={state.customShows}
					activeCustomShowId={state.activeCustomShowId}
					onSetActiveCustomShowId={state.setActiveCustomShowId}
					onRunCustomShow={() => setCustomShowRunRequest((count) => count + 1)}
					selectedElements={state.selectedElements}
					isEncryptedDialogOpen={isEncryptedDialogOpen}
					setIsEncryptedDialogOpen={setIsEncryptedDialogOpen}
					showKeepAnnotationsDialog={showKeepAnnotationsDialog}
					onKeepAnnotations={handleKeepAnnotations}
					onDiscardAnnotations={handleDiscardAnnotations}
				/>

				{/* Ctrl/Cmd+Alt+V and the post-paste follow-up toolbar. */}
				<PasteSpecialDialog
					isOpen={
						editorOps.pasteSpecial.isPasteSpecialDialogOpen &&
						isDialogAvailable(customizationResolved, 'pasteSpecial')
					}
					onCancel={editorOps.pasteSpecial.closePasteSpecialDialog}
					onConfirm={(format) => {
						void editorOps.pasteSpecial.pasteWithFormat(format);
					}}
				/>
				<PasteOptionsToolbar
					elementId={editorOps.pasteSpecial.pasteOptionsToolbar?.[0]?.id ?? null}
					onChoose={(format) => {
						void editorOps.pasteSpecial.reformatPastedElements(format);
						editorOps.pasteSpecial.dismissPasteOptionsToolbar();
					}}
					onDismiss={editorOps.pasteSpecial.dismissPasteOptionsToolbar}
				/>

				{/* A running show has no editor chrome, and this prompt is modal: left
				    mounted it puts a full-area backdrop over the stage that swallows
				    action-button clicks. The offer is deferred, not dropped. */}
				<AutosaveRecoveryDialog
					prompt={
						shouldShowAutosaveRecoveryPrompt({
							prompt: recovery.prompt,
							presenting: mode === 'present',
						})
							? recovery.prompt
							: null
					}
					onRestore={recovery.restore}
					onDiscard={recovery.discard}
					busy={recovery.discarding}
				/>

				<SettingsDialog
					isOpen={isSettingsOpen && optionsAvailable}
					onClose={() => setIsSettingsOpen(false)}
					options={viewerOptions}
					hiddenActions={hiddenActions}
					onOptionChange={(group, key, value) => optionsStore.setValue(group, key, value)}
					onRestoreOptions={(snapshot) => optionsStore.setOptions(snapshot)}
					onRibbonLayoutChange={(layout) => optionsStore.setRibbonLayout(layout)}
					onQuickAccessCommandsChange={(commandIds) =>
						optionsStore.setQuickAccessCommands(commandIds)
					}
					onResetOptions={(group) => optionsStore.reset(group)}
					onClearCache={handleClearOptionsCache}
					addinStatus={addinStatus}
					themeKey={themeKey}
					availableThemes={themeCatalog}
					onSelectTheme={handleThemeChange}
					localeCode={localeCode}
					availableLocales={resolvedLocales}
					languageSelectable={languageSelectable}
					onSelectLocale={handleLocaleChange}
					aiEnabled={aiEnabled}
					customFontFamilies={customFontFamilies}
					onCustomFontRegistered={handleCustomFontRegistered}
				/>

				{isHeaderFooterOpen && (
					<HeaderFooterPanel
						headerFooter={state.headerFooter}
						onUpdate={(patch) => state.setHeaderFooter((current) => ({ ...current, ...patch }))}
						onApplyToAll={() => {
							history.markDirty();
							setIsHeaderFooterOpen(false);
						}}
						onApplyToCurrent={() => {
							history.markDirty();
							setIsHeaderFooterOpen(false);
						}}
						onClose={() => setIsHeaderFooterOpen(false)}
					/>
				)}

				<ShareDialog
					open={isShareDialogOpen && shareAvailable}
					onClose={() => setIsShareDialogOpen(false)}
					activeCollaboration={collaboration}
					onStartCollaboration={onStartCollaboration}
					onStopCollaboration={onStopCollaboration}
					preconfigured={Boolean(collaboration)}
					defaultRoomId={shareDefaults?.roomId}
					defaultUserName={shareDefaults?.userName}
					defaultServerUrl={shareDefaults?.serverUrl}
				/>

				<BroadcastDialog
					open={
						dialogs.isBroadcastDialogOpen && isDialogAvailable(customizationResolved, 'broadcast')
					}
					onClose={() => dialogs.setIsBroadcastDialogOpen(false)}
					onStartBroadcast={onStartCollaboration}
					onStopBroadcast={onStopCollaboration}
					onStartPresenting={() => handleSetMode('present')}
					defaultRoomId={shareDefaults?.roomId}
					defaultUserName={shareDefaults?.userName}
					defaultServerUrl={shareDefaults?.serverUrl}
				/>

				<ViewerOverlays
					isShortcutHelpOpen={state.isShortcutHelpOpen}
					isAccessibilityPanelOpen={state.isAccessibilityPanelOpen}
					showSlideSorter={state.showSlideSorter}
					showReadingView={state.showReadingView}
					showOutlineView={state.showOutlineView}
					notesPage={
						state.showNotesPage && {
							deckLoad,
							notesSize: state.notesCanvasSize,
							notesMaster: state.notesMaster,
							mediaDataUrls: state.mediaDataUrls,
							theme: state.theme,
							tableStyleMap: state.tableStyleMap,
							fieldSources: {
								headerFooter: state.headerFooter,
								customProperties: state.customProperties,
								firstSlideNumber: state.firstSlideNumber,
							},
						}
					}
					onUpdateNotes={propertyHandlers.handleUpdateNotes}
					onUpdateNotesShapes={propertyHandlers.handleUpdateNotesShapes}
					onCloseNotesPage={() => state.setShowNotesPage(false)}
					templateElements={state.templateElements}
					templateElementsBySlideId={state.templateElementsBySlideId}
					accessibilityIssues={state.accessibilityIssues}
					slides={slides}
					activeSlideIndex={activeSlideIndex}
					canvasSize={canvasSize}
					canEdit={canEdit}
					sectionGroups={slideSectionGroups}
					onCloseShortcuts={() => state.setIsShortcutHelpOpen(false)}
					onCloseAccessibility={() => state.setIsAccessibilityPanelOpen(false)}
					onSelectSlide={(i) => {
						state.setActiveSlideIndex(i);
						state.setShowSlideSorter(false);
					}}
					onMoveSlide={editorOps.slideOps.handleMoveSlide}
					onDeleteSlides={editorOps.slideOps.handleDeleteSlides}
					onDuplicateSlides={editorOps.slideOps.handleDuplicateSlides}
					onPasteSlides={editorOps.slideOps.handlePasteSlides}
					onCopySystemSlides={(indexes) => slidePackageClipboardRef.current!.copy(indexes)}
					canCopy={isCopyAllowed(customizationResolved)}
					getDeck={() => handlerRef.current}
					onPasteSystemSlides={(insertAt) => slidePackageClipboardRef.current!.paste(insertAt)}
					onToggleHideSlides={editorOps.slideOps.handleToggleHideSlides}
					onCloseSorter={() => state.setShowSlideSorter(false)}
					onCloseReadingView={(slideIndex) => {
						// Leaving a view returns the editor to the slide that was on
						// screen, exactly as leaving PowerPoint's Reading View does.
						state.setShowReadingView(false);
						state.setActiveSlideIndex(slideIndex);
					}}
					onCloseOutlineView={() => state.setShowOutlineView(false)}
					setSlides={state.setSlides}
					setActiveSlideIndex={state.setActiveSlideIndex}
					bumpHistory={() => state.setPointerCommitNonce((n) => n + 1)}
					reducedMotion={reducedMotion}
					onToggleReducedMotion={toggleReducedMotion}
				/>

				<ViewerPresentationLayer
					mode={mode}
					slides={displaySlides}
					canvasSize={canvasSize}
					templateElements={state.templateElements}
					presentation={presentation}
					activeCustomShow={activeCustomShow}
					authoredRange={authoredRange}
					onExitPresentation={() => handleSetMode('edit')}
					onUpdateNotes={propertyHandlers.handleUpdateNotes}
					isMobile={isMobile}
					captionsOn={areCaptionsOn(state.presentationProperties, customizationResolved)}
					onToggleCaptions={dialogs.handleToggleSubtitles}
				/>
			</div>
		);

		// The CollaborationProvider is rendered UNCONDITIONALLY, wrapping the same
		// children whether or not a session is active. Gating it behind a ternary
		// changed the React tree shape the moment collaboration started, which
		// unmounted and remounted the entire editor subtree; that remount could
		// leave the ResizeObserver-driven narrow-viewport breakpoint stuck in the
		// compact mobile UI on a desktop viewport. When `collaboration` is
		// undefined the provider stays dormant (no transport, null context), so
		// its sync/follow children below are inert no-ops.
		//
		// Each 3D flag ANDs the host's own opt-in prop with the viewer user's
		// Options > Advanced > "Disable 3D rendering" override, so a user on
		// underpowered hardware can fall back to flat 2D even in a deck the host
		// enabled 3D for. See `resolve3DRenderingFlags`.
		const effective3D = resolve3DRenderingFlags(
			{ smartArt3D, surfaceChart3D, barChart3D, lineChart3D, areaChart3D, pieChart3D },
			viewerOptions,
		);
		const showMediaControls = readSlideShowOption(state.presentationProperties, 'mediaControls');
		const playNarrations = readSlideShowOption(state.presentationProperties, 'playNarrations');
		return (
			// `ViewerOptionsContext` is how every deeply-nested chrome piece (the
			// toolbar, title bar, Quick Access strip, print dialog, canvas
			// hyperlink gate, share dialog) reads the live File > Options
			// snapshot without threading it through each intermediate prop list.
			// Nothing previously provided it, so every one of those consumers was
			// silently reading `DEFAULT_VIEWER_OPTIONS` forever, no matter what
			// the user changed in the Options dialog.
			<ViewerOptionsProvider options={viewerOptions} store={optionsStore}>
				<ViewerCustomizationContext.Provider value={customizationResolved}>
					<ViewerStorageContext.Provider value={hostStorage}>
						<ViewerCloudFilesContext.Provider value={cloudFiles}>
							<ViewerRegionBaseContext.Provider value={regionBase}>
								<RibbonAddInsContext.Provider value={ribbonAddIns ?? NO_RIBBON_ADD_INS}>
									<AccountAuthContext.Provider value={accountAuth}>
										<Rendering3DFlagsContext.Provider value={effective3D}>
											<ShowMediaControlsContext.Provider value={showMediaControls}>
												<PlayNarrationsContext.Provider value={playNarrations}>
													<LinkedContentContext.Provider value={externalContent.allowed}>
														<ViewerThemeProvider theme={effectiveTheme}>
															<CollaborationProvider
																// A room never sees part of a deck.
																config={deckLoading ? undefined : collaboration}
																canvasWidth={canvasSize.width}
																canvasHeight={canvasSize.height}
															>
																<CollaborationStateReporter
																	onChange={onCollaborationChange}
																	onStatus={onCollaborationStatus}
																	setToasts={compatToastsState.setToasts}
																/>
																<CollaborationDocumentSync
																	history={history}
																	slides={galleryDeckStyle.held()?.slides ?? slides}
																	templateElementsBySlideId={
																		galleryDeckStyle.held()?.templateElementsBySlideId ??
																		templateElementsBySlideId
																	}
																	setSlides={setRoomSlides}
																	updateTemplateElements={updateRoomTemplates}
																	handlerRef={handlerRef}
																	content={content}
																	loadVersion={loadVersion}
																	loadOrigin={loadOrigin}
																	livePatcher={state.livePatcher}
																	onReadOnlyChange={setCollaborationReadOnly}
																	onRoomReplacedDeck={countDeckReplacement}
																	isPaused={isDeckStyleHeld}
																	mediaDataUrls={state.mediaDataUrls}
																	deckSaveState={{
																		firstSlideNumber: state.firstSlideNumber,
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
																			current: state.slideSizeEmu,
																			canvas: canvasSize,
																		}).size,
																		tableStyleMap: state.tableStyleMap,
																		tableStylesDefaultId: state.tableStylesDefaultId,
																		tableStylesToDelete: state.tableStylesToDelete,
																		embedFonts: dialogs.embedFontsEnabled,
																	}}
																/>
																<CollaborationFollowLayer
																	activeSlideIndex={activeSlideIndex}
																	setActiveSlideIndex={state.setActiveSlideIndex}
																	slideCount={slides.length}
																/>
																<ShapeFormatContext.Provider value={shapeFormat}>
																	<RibbonGalleryCommandsContext.Provider value={ribbonGalleries}>
																		<ChartFormatContext.Provider value={chartFormat}>
																			<CommentReadContext.Provider value={commentRead}>
																				<DesignerProvider
																					designer={designer}
																					activeSlideIndex={activeSlideIndex}
																				>
																					<CoachProvider value={rehearseWithCoach}>
																						<NarrationProvider value={recordNarration}>
																							{viewerContent}
																						</NarrationProvider>
																					</CoachProvider>
																				</DesignerProvider>
																			</CommentReadContext.Provider>
																		</ChartFormatContext.Provider>
																	</RibbonGalleryCommandsContext.Provider>
																</ShapeFormatContext.Provider>
															</CollaborationProvider>
														</ViewerThemeProvider>
													</LinkedContentContext.Provider>
												</PlayNarrationsContext.Provider>
											</ShowMediaControlsContext.Provider>
										</Rendering3DFlagsContext.Provider>
									</AccountAuthContext.Provider>
								</RibbonAddInsContext.Provider>
							</ViewerRegionBaseContext.Provider>
						</ViewerCloudFilesContext.Provider>
					</ViewerStorageContext.Provider>
				</ViewerCustomizationContext.Provider>
			</ViewerOptionsProvider>
		);
	},
);

/**
 * Root React component for the PowerPoint viewer/editor.
 *
 * Accepts binary `.pptx` content and renders a full-featured editor with
 * slide canvas, toolbar, inspector panels, presentation mode, and more.
 *
 * Uses `forwardRef` to expose a `PowerPointViewerHandle` for imperative
 * access (e.g. serialising the current content for saving).
 */
export const PowerPointViewer = /* @__PURE__ */ withDisplayName(
	PowerPointViewerComponent,
	'PowerPointViewer',
);

/* ------------------------------------------------------------------ */
/*  Collaboration sub-components (only rendered when collab is active) */
/* ------------------------------------------------------------------ */

/**
 * Renders the `CollaborationStatusIndicator` for the status bar.
 * Must be rendered inside a `CollaborationProvider`.
 */
function CollaborationStatusStrip() {
	const collab = useCollaboration();
	if (!collab) {
		return null;
	}
	return (
		<CollaborationStatusIndicator
			status={collab.status}
			connectedCount={collab.connectedCount}
			failure={collab.failure}
			onRetry={collab.retry}
		/>
	);
}

/**
 * Reports the shared `CollaborationState` to the host's `onCollaborationChange`.
 * Must be rendered inside a `CollaborationProvider`; renders nothing.
 */
function CollaborationStateReporter({
	onChange,
	onStatus,
	setToasts,
}: {
	onChange: PowerPointViewerProps['onCollaborationChange'];
	onStatus: PowerPointViewerProps['onCollaborationStatus'];
	setToasts: UseCompatibilityToastsStateResult['setToasts'];
}) {
	const collab = useCollaboration();
	useCollaborationStateReport(collab, onChange);
	// Say why sharing stopped, when the room sent an update this viewer refused.
	useCollaborationRefusalToast(collab?.refusal, setToasts);
	useReportOnChange<ConnectionStatus>(collab?.status ?? 'disconnected', onStatus, 'disconnected');
	return null;
}

/**
 * Handles syncing slide state with the Yjs document when collaboration is active.
 * Must be rendered inside a `CollaborationProvider`.
 */
function CollaborationDocumentSync({
	slides,
	templateElementsBySlideId,
	setSlides,
	content,
	loadVersion,
	loadOrigin,
	livePatcher,
	deckSaveState,
	onReadOnlyChange,
	onRoomReplacedDeck,
	isPaused,
	history,
	mediaDataUrls,
	handlerRef,
	updateTemplateElements,
}: {
	history: CollaborationHistoryTarget;
	/** Read a co-author's layout from the open file: see `useRoomLayoutArtwork`. */
	handlerRef: RoomLayoutArtworkInput['handlerRef'];
	updateTemplateElements: RoomLayoutArtworkInput['updateTemplateElements'];
	mediaDataUrls: ReadonlyMap<string, string>;
	slides: PptxSlide[];
	templateElementsBySlideId: Record<string, PptxElement[]>;
	setSlides: React.Dispatch<React.SetStateAction<PptxSlide[]>>;
	content: ArrayBuffer | Uint8Array | null;
	loadVersion: number;
	loadOrigin: CollabLoadOrigin;
	livePatcher: CollaborationLivePatcher;
	onReadOnlyChange: (readOnly: boolean) => void;
	onRoomReplacedDeck: () => void;
	/** A Design gallery preview shows, which is never sent to collaborators. */
	isPaused: () => boolean;
	/**
	 * Session-level save-option state (view properties, table styles, tags,
	 * deck properties, ...), snapshotted fresh every render. Read through a
	 * ref (see `deckSaveStateRef` below) so `getSaveOptions`'s identity stays
	 * stable and does not re-subscribe the write-back scheduler on every edit.
	 */
	deckSaveState: DeckSaveState;
}) {
	const collab = useCollaboration();
	useCollaborationDocumentSync({
		collaboration: collab,
		history,
		slides,
		templateElementsBySlideId,
		setSlides,
		content,
		loadVersion,
		loadOrigin,
		livePatcher,
		deckSaveState,
		onReadOnlyChange,
		onRoomReplacedDeck,
		isPaused,
		mediaDataUrls,
		handlerRef,
		updateTemplateElements,
	});
	return null;
}

/**
 * Follow-mode layer: renders the manual {@link FollowModeBar} (click a peer to
 * mirror their active slide) and keeps the one-way broadcast auto-follow alive.
 * Manual follow takes precedence: while the local user is following a peer, the
 * broadcaster auto-follow stands down so the two do not fight over navigation.
 * It also publishes the local active slide, since it stays mounted in every
 * view (a broadcast presenter runs the slide show, where no edit canvas is).
 * Must be rendered inside a `CollaborationProvider`.
 */
function CollaborationFollowLayer({
	activeSlideIndex,
	setActiveSlideIndex,
	slideCount,
}: {
	activeSlideIndex: number;
	setActiveSlideIndex: (index: number) => void;
	slideCount: number;
}) {
	const collab = useCollaboration();
	useActiveSlidePresence(collab, activeSlideIndex);
	const { followedClientId, followUser } = useFollowMode({
		collab,
		activeSlideIndex,
		setActiveSlideIndex,
		slideCount,
	});
	useBroadcastFollower({
		collab,
		activeSlideIndex,
		setActiveSlideIndex,
		slideCount,
		paused: followedClientId !== null,
	});

	if (!collab) {
		return null;
	}
	return (
		<div className='pointer-events-none fixed inset-x-0 top-2 z-[1100] flex justify-center px-2'>
			<div className='pointer-events-auto'>
				<FollowModeBar
					presences={collab.remoteUsers}
					followedClientId={followedClientId}
					onFollow={followUser}
				/>
			</div>
		</div>
	);
}
