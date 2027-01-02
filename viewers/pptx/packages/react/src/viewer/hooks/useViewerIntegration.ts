import type {
	CloudDocumentController,
	CollaborationOutputTracker,
	DocumentStorage,
	GoogleFontsOption,
	HostFontsOption,
	PdfExportSettings,
	PptxLoadLimits,
	VectorPdfExportResult,
} from 'ooxml-ui/pptx';
import type {
	AutosaveRecord,
	CompatibilityWarningToast,
	ReadOnlyRecommendation,
	ResolvedCustomization,
	PowerPointViewerAPI,
	ViewerAutosaveStatus,
	ViewerCustomizationApi,
	ViewerMode,
} from 'ooxml-ui/pptx';
import {
	autosaveStatusKind,
	clampZoomScale,
	createDrawingControls,
	gateHostAiBridge,
	HostSlides,
	gateViewerEdits,
	isPendingSlide,
	createCustomizationController,
	prepareElementForInsertion,
	resolveReportedViewerMode,
	slideSpaceElement,
} from 'ooxml-ui/pptx';
import type { PptxAiBridge } from 'ooxml-ui/pptx/ai/host';
import type {
	PptxCoreProperties,
	PptxElement,
	PptxHandler,
	PptxModifyVerifier,
	PptxSlide,
} from 'pptx-viewer-core';
/**
 * useViewerIntegration: Wires pointer handling, content lifecycle,
 * I/O, annotations, recovery, imperative handle, parent callbacks,
 * and keyboard shortcuts into the viewer orchestrator.
 */
import { useCallback, useEffect, useImperativeHandle, useRef, useState } from 'react';
import type { Dispatch, ForwardedRef, RefObject, SetStateAction } from 'react';

import type { DrawingTool, PowerPointViewerHandle } from '../types';
import type { AnnotationHandlersResult } from './useAnnotationHandlers';
import { useAnnotationHandlers } from './useAnnotationHandlers';
import type { AutosaveStatus } from './useAutosave';
import { useContentLifecycle } from './useContentLifecycle';
import type { UseContentLifecycleInput } from './useContentLifecycle';
import type { EditorHistoryResult } from './useEditorHistory';
import type { EditorOperationsResult } from './useEditorOperations';
import { useElementUpdateBatch } from './useElementUpdateBatch';
import { useHostFonts } from './useHostFonts';
import type { IOHandlersResult } from './useIOHandlers';
import { useIOHandlers } from './useIOHandlers';
import { useKeyboardShortcutWiring } from './useKeyboardShortcutWiring';
import type { UseLoadContentResult } from './useLoadContent';
import { usePointerHandlers } from './usePointerHandlers';
import { usePowerPointVba } from './usePowerPointVba';
import type { PresentationSetupResult } from './usePresentationSetup';
import { useRecoveryDetection } from './useRecoveryDetection';
import type { UseRecoveryDetectionResult } from './useRecoveryDetection';
import { useReportOnChange } from './useReportOnChange';
import { useSaveRevision } from './useSaveRevision';
import type { ViewerState } from './useViewerState';
import type { UseZoomViewportResult } from './useZoomViewport';
import type { ViewerDialogsResult } from './viewer-dialog-types';

// ---------------------------------------------------------------------------
// Input
// ---------------------------------------------------------------------------

export interface UseViewerIntegrationInput {
	transformCommittedText?: (text: string, previous?: string) => string;
	state: ViewerState;
	zoom: UseZoomViewportResult;
	history: EditorHistoryResult;
	presentation: PresentationSetupResult['presentation'];
	annotations: PresentationSetupResult['annotations'];
	actionSoundHandlerRef: PresentationSetupResult['actionSoundHandlerRef'];
	editorOps: EditorOperationsResult;
	dialogs: ViewerDialogsResult;
	gridSpacingPx: number;
	content: ArrayBuffer | Uint8Array | null;
	filePath: string | undefined;
	fileName?: string;
	/**
	 * Whether autosave actually runs: the shared `resolveAutosaveActivation`
	 * verdict (host `autosave` prop as a ceiling, title-bar toggle inside it).
	 */
	autosaveEnabled: boolean;
	/** Host `storage` prop: Save goes to it, and so do recovery snapshots when it keeps them. */
	storage?: DocumentStorage;
	/** A Save / Save As failed: report it to the host and the user. */
	onSaveError?: (error: unknown) => void;
	/**
	 * Whether the host permits autosave at all. Only the recovery prompt needs
	 * this separately from `autosaveEnabled`: a user who merely switched the
	 * toggle off should still be offered a snapshot from before the crash.
	 */
	autosaveAllowed?: boolean;
	/**
	 * The resolved cadence in milliseconds (shared `resolveAutosaveIntervalMs`).
	 * Optional: omitting it keeps the shared 120s AutoRecover default.
	 */
	autosaveIntervalMs?: number;
	/** The deck is open in a shared session; forwarded to `useContentLifecycle` -> `useSerialize`. */
	sharedSession?: boolean;
	/** File > Options > Trust Center > "Allow external content"; forwarded to `useContentLifecycle`. */
	allowExternalImages?: boolean;
	/** Lets a long deck open for editing before all of it has parsed (see `useLoadContent`). */
	earlyOpen?: UseContentLifecycleInput['earlyOpen'];
	/** Host `initialSlide` prop: the slide shown after each load; forwarded to `useContentLifecycle`. */
	initialSlide?: number;
	/** Host `googleFonts` prop: the Google Fonts fallback policy; forwarded to `useFontInjection`. */
	googleFonts?: GoogleFontsOption;
	/** Host `limits` prop: the load limits; forwarded to `useContentLifecycle`. */
	limits?: PptxLoadLimits;
	/**
	 * Host `fonts` prop: font files registered (`useHostFonts`) before the deck load starts; the
	 * load waits for them and the vector PDF embeds them.
	 */
	fonts?: HostFontsOption;
	/** Forwarded to `useContentLifecycle` -> `useLoadContent`: see `useReadOnlyRecommendationState`. */
	setReadOnlyRecommendation: Dispatch<SetStateAction<ReadOnlyRecommendation>>;
	/** Forwarded to `useContentLifecycle` -> `useLoadContent`: see `useReadOnlyRecommendationState`. */
	setModifyVerifier: Dispatch<SetStateAction<PptxModifyVerifier | undefined>>;
	/** Forwarded to `useContentLifecycle` -> `useLoadContent`: see `useCompatibilityToastsState`. */
	setCompatToasts: Dispatch<SetStateAction<CompatibilityWarningToast[]>>;
	canEdit: boolean;
	/**
	 * Drop the crash-recovery copy once the host acknowledged the current revision (honours
	 * Options > Save > "keep the last AutoRecover version"). Default: keep it.
	 */
	discardRecoveryOnHostSave?: () => void;
	/** Tells whether File > New started the open document and it has no file yet. */
	cloudDocument?: CloudDocumentController | undefined;
	/** The name of an open document that is not the host's; `filePath` is only its recovery key. */
	ownFileName?: string | undefined;
	/** Forwarded to {@link useContentLifecycle}. */
	trackOutput?: CollaborationOutputTracker | undefined;
	/** Additional insertion gate for a headless host's loaded read-only recommendation. */
	canInsertElement?: boolean;
	/**
	 * Options > Advanced > "Prompt to keep ink annotations when exiting"
	 * (default true). When false, exiting a slide show with annotations
	 * skips the dialog and keeps them silently.
	 */
	promptKeepInkAnnotations?: boolean;
	/**
	 * File > Options > Advanced > "Image Size and Quality", resolved via the
	 * shared `resolveImageResolutionScale`. Threaded into PNG/PDF export and
	 * copy-slide-as-image so the option actually controls output resolution.
	 */
	imageExportScale?: number;
	/**
	 * The raw `resolveImageResolutionScale(viewerOptions)` multiplier, fed into
	 * GIF/video export's shared `resolveExportCaptureDecision`. See the
	 * matching field on `UseExportHandlersInput`.
	 */
	imageResolutionScale?: number;
	/** File > Options > Advanced > Save as PDF (vector pages or pictures, hidden slides). */
	pdfExportSettings?: PdfExportSettings;
	/** The host's `onPdfExportReport`: what a vector PDF export approximated. */
	onPdfExportReport?: ((result: VectorPdfExportResult) => void) | undefined;
	mode: ViewerState['mode'];
	slides: PptxSlide[];
	activeSlide: PptxSlide | undefined;
	activeSlideIndex: number;
	canvasSize: ViewerState['canvasSize'];
	loading: boolean;
	error: string | null;
	ref: ForwardedRef<PowerPointViewerHandle>;
	setContent: Dispatch<SetStateAction<ArrayBuffer | Uint8Array | null>>;
	/** Version History: open a kept version in this presentation's place. */
	restoreVersion: (bytes: Uint8Array) => void;
	onContentChange: ((content: Uint8Array) => void) | undefined;
	onDirtyChange: ((dirty: boolean) => void) | undefined;
	onActiveSlideChange: ((index: number) => void) | undefined;
	onModeChange: ((mode: ViewerMode) => void) | undefined;
	/** The host's `onActiveToolChange`: another Draw tab tool. */
	onActiveToolChange?: ((tool: DrawingTool) => void) | undefined;
	onZoomChange: ((zoom: number) => void) | undefined;
	onSelectionChange: ((ids: string[]) => void) | undefined;
	onSlideCountChange: ((count: number) => void) | undefined;
	/** The host's `onAutosave`: bytes of each recovery snapshot written. */
	onAutosave?: ((content: Uint8Array) => void) | undefined;
	/** What the AutoSave switch does to the live changes of the open file. */
	setLiveEnabled?: (isEnabled: boolean) => void;
	/** The viewer's AI bridge (`useViewerAiBridge`), built after this hook; read when a host asks. */
	aiBridgeRef: RefObject<PptxAiBridge | null>;
	/** The host's `onAutosaveStatus`: every autosave lifecycle transition. */
	onAutosaveStatus?: ((status: ViewerAutosaveStatus) => void) | undefined;
	/** The host's `onAutosaveRecovery`: a recovery snapshot was offered. */
	onAutosaveRecovery?: ((record: AutosaveRecord) => void) | undefined;
	/** The host's `onPropertiesChange`: a document-properties edit. */
	onPropertiesChange?: ((updates: Partial<PptxCoreProperties>) => void) | undefined;
	/** The host's `onNotesUpdate`: a speaker-notes edit. */
	onNotesUpdate?: ((notes: string) => void) | undefined;
	/** The host's `onPresentationChange`: slide show mode entered or left. */
	onPresentationChange?: ((presenting: boolean) => void) | undefined;
	/** Host UI customisation helpers, spread onto the imperative handle. */
	customizationApi?: ViewerCustomizationApi;
	/** Resolved host UI customisation, read by the keyboard shortcuts. */
	customization?: ResolvedCustomization;
}

// ---------------------------------------------------------------------------
// Output
// ---------------------------------------------------------------------------

export interface ViewerIntegrationResult {
	exportHandlers: IOHandlersResult['exportHandlers'];
	printHandlers: IOHandlersResult['printHandlers'];
	themeHandlers: IOHandlersResult['themeHandlers'];
	propertyHandlers: IOHandlersResult['propertyHandlers'];
	showKeepAnnotationsDialog: AnnotationHandlersResult['showKeepAnnotationsDialog'];
	handleSetMode: AnnotationHandlersResult['handleSetMode'];
	handleKeepAnnotations: AnnotationHandlersResult['handleKeepAnnotations'];
	handleDiscardAnnotations: AnnotationHandlersResult['handleDiscardAnnotations'];
	handleEnterPresenterView: AnnotationHandlersResult['handleEnterPresenterView'];
	handleEnterRehearsalMode: AnnotationHandlersResult['handleEnterRehearsalMode'];
	autosaveStatus: AutosaveStatus;
	/** Call before File > New swaps the slides (see `AutosaveController.releaseDocument`). */
	releaseDocument: (discard?: boolean) => void;
	/** The values a save is built from, read fresh (File > Save compares them before and after). */
	getChangeSources: () => readonly unknown[];
	/** What a save waits for first (see `ContentLifecycleResult`). */
	whenDeckLoaded: () => Promise<void> | undefined;
	/** The crash-recovery prompt (shared descriptor) plus its accept/decline actions. */
	recovery: UseRecoveryDetectionResult;
	isEncryptedDialogOpen: boolean;
	setIsEncryptedDialogOpen: Dispatch<SetStateAction<boolean>>;
	/** Stable `PowerPointViewerAPI` view of the live handle (region `context.viewer`). */
	viewerApi: PowerPointViewerAPI;
	/** The loaded core handler, exposed for the AI bridge (`getHandler`). */
	handlerRef: RefObject<PptxHandler | null>;
	/** Families the host `fonts` registered and loaded, for the ribbon's font pickers. */
	hostFontFamilies: readonly string[];
	/**
	 * Bumped each time the load pipeline finishes applying parsed content to
	 * viewer state. Collaboration watches it to re-adopt the shared doc's
	 * slides when a local load lands mid-session (see useYjsDocumentSync).
	 */
	loadVersion: number;
	/** See `useLoadContent`: the open deck goes on with a newer version of its file. */
	adoptVersion: UseLoadContentResult['adoptVersion'];
	serializeSlides: () => Promise<Uint8Array | null>;
	/**
	 * Bumped each time a deck comes on screen. A long deck opens before its load has finished, so
	 * what starts over with another deck, and must survive the rest of the load, follows this one.
	 */
	shownVersion: number;
}

// ---------------------------------------------------------------------------
// Hook
// ---------------------------------------------------------------------------

export function useViewerIntegration(input: UseViewerIntegrationInput): ViewerIntegrationResult {
	const {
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
		autosaveEnabled,
		autosaveAllowed = true,
		autosaveIntervalMs,
		sharedSession,
		allowExternalImages,
		initialSlide,
		googleFonts,
		limits,
		fonts,
		setReadOnlyRecommendation,
		setModifyVerifier,
		setCompatToasts,
		canEdit,
		canInsertElement = true,
		promptKeepInkAnnotations,
		imageExportScale,
		imageResolutionScale,
		pdfExportSettings,
		mode,
		slides,
		activeSlide,
		activeSlideIndex,
		canvasSize,
		loading,
		error,
		ref,
		setContent,
		onContentChange,
		onDirtyChange,
		onActiveSlideChange,
		onModeChange,
		onActiveToolChange,
		onZoomChange,
		onSelectionChange,
		onSlideCountChange,
		onAutosave,
		onAutosaveStatus,
		onAutosaveRecovery,
		onPropertiesChange,
		onNotesUpdate,
		onPresentationChange,
	} = input;

	// ── Global pointer handlers for drag / resize / adjustment ────
	usePointerHandlers({
		editorScale: zoom.editorScale,
		canvasStageRef: zoom.canvasStageRef,
		canvasSize,
		activeSlide,
		activeSlideIndex,
		gridSpacingPx,
		dragStateRef: state.dragStateRef,
		resizeStateRef: state.resizeStateRef,
		shapeAdjustmentDragStateRef: state.shapeAdjustmentDragStateRef,
		marqueeStateRef: state.marqueeStateRef,
		justInteractedRef: state.justInteractedRef,
		editTemplateMode: state.editTemplateMode,
		snapToGrid: state.snapToGrid,
		snapToShape: state.snapToShape,
		guides: state.guides,
		templateElements: state.templateElements,
		elementLookup: state.elementLookup,
		setMarqueeSelectionState: state.setMarqueeSelectionState,
		setSnapLines: state.setSnapLines,
		setTemplateElementsBySlideId: state.setTemplateElementsBySlideId,
		setPointerCommitNonce: state.setPointerCommitNonce,
		effectiveSelectedIds: state.effectiveSelectedIds,
		applySelection: editorOps.ops.applySelection,
		clearSelection: editorOps.ops.clearSelection,
		updateSlides: editorOps.ops.updateSlides,
		updateElementById: editorOps.ops.updateElementById,
		markDirty: history.markDirty,
		livePatcher: state.livePatcher,
		gestureRef: state.gestureControllerRef,
	});

	// ── Host fonts: applied in effects declared before the load effect, so the load sees them ──
	const hostFonts = useHostFonts(fonts, state.containerRef);

	// ── Content lifecycle (load, font, serialize, autosave) ───────
	const [isEncryptedDialogOpen, setIsEncryptedDialogOpen] = useState(false);
	const [loadVersion, setLoadVersion] = useState(0);
	const [shownVersion, setShownVersion] = useState(0);
	const [adoptedVersions, setAdoptedVersions] = useState(0);
	const {
		handlerRef,
		adoptVersion: adoptPackage,
		serializeSlides,
		autosaveStatus,
		releaseDocument,
		getChangeSources,
		whenDeckLoaded,
	} = useContentLifecycle({
		earlyOpen: input.earlyOpen,
		content,
		filePath,
		storage,
		autosaveEnabled,
		autosaveIntervalMs,
		onAutosave,
		// The File > Fonts toggle, finally reaching a save call.
		embedFonts: dialogs.embedFontsEnabled,
		sharedSession,
		slides,
		state,
		history,
		ops: editorOps.ops,
		transformCommittedText: input.transformCommittedText,
		trackOutput: input.trackOutput,
		actionSoundHandlerRef,
		setIsEncryptedDialogOpen,
		password: dialogs.presentationPassword ?? undefined,
		onContentApplied: () => setLoadVersion((v) => v + 1),
		onDeckShown: () => setShownVersion((v) => v + 1),
		allowExternalImages,
		initialSlide,
		googleFonts,
		hostFonts: hostFonts.hostFontsRef,
		limits,
		setReadOnlyRecommendation,
		setModifyVerifier,
		setCompatToasts,
	});

	// The render that shows the finished deck is committed: whatever waited for it runs now.
	const { progressiveDeckRef } = state;
	useEffect(() => {
		progressiveDeckRef.current?.finish();
		// oxlint-disable-next-line react/exhaustive-effect-dependencies -- `loadVersion` is the trigger
	}, [loadVersion, progressiveDeckRef]);

	const adoptVersion = useCallback<UseLoadContentResult['adoptVersion']>(
		(version) => {
			adoptPackage(version);
			actionSoundHandlerRef.current = version.handler;
			setAdoptedVersions((count) => count + 1);
		},
		[adoptPackage, actionSoundHandlerRef],
	);

	// ── I/O handlers (export, print, theme, properties) ───────────
	// Observe another VBA edit even while the dirty flag is already set.
	const [, refreshVba] = useState(0);
	const updateElements = useElementUpdateBatch(input);
	const deckReady = !state.loading && !state.deckLoading && !state.error;
	usePowerPointVba(state.containerRef, handlerRef, deckReady, loadVersion + adoptedVersions, {
		name: () => input.fileName ?? filePath,
		locale: () => state.containerRef.current?.closest<HTMLElement>('[lang]')?.lang || 'en',
		readOnly: () => !canEdit,
		slides: () => state.slidesRef.current,
		editingText: () => !!state.inlineEditingElementIdRef.current,
		updateElements: (updates, mayCommit) => updateElements(updates, undefined, mayCommit),
		activeContent: () => input.customization?.activeContent,
		onChange: () => {
			state.setIsDirty(true);
			refreshVba((value) => value + 1);
		},
	});

	const { exportHandlers, printHandlers, themeHandlers, propertyHandlers } = useIOHandlers({
		state,
		slides,
		activeSlideIndex,
		canvasSize,
		filePath: input.ownFileName ?? filePath,
		storage,
		onSaveError: input.onSaveError,
		onSaveNotice: (toast) =>
			setCompatToasts((prev) => [toast, ...prev.filter((entry) => entry.id !== toast.id)]),
		history,
		ops: editorOps.ops,
		zoom,
		handlerRef,
		serializeSlides,
		setContent: input.restoreVersion,
		onPropertiesChange,
		onNotesUpdate,
		allowExternalImages,
		imageExportScale,
		imageResolutionScale,
		pdfExportSettings,
		// File > Export > PDF: its options dialog mounts in the viewer root; the approximation
		// notice joins the compatibility toast stack, replacing an earlier PDF notice.
		pdfExportContainerRef: state.containerRef,
		notifyPdfExport: (toast) =>
			setCompatToasts((prev) => [toast, ...prev.filter((entry) => entry.id !== toast.id)]),
		dismissPdfExportNotice: (id) =>
			setCompatToasts((prev) => prev.filter((entry) => entry.id !== id)),
		onPdfExportReport: input.onPdfExportReport,
		hostFonts: hostFonts.hostFontsRef,
	});

	// ── Mode switching with annotation awareness ──────────────────
	const {
		showKeepAnnotationsDialog,
		handleSetMode,
		handleKeepAnnotations,
		handleDiscardAnnotations,
		handleEnterPresenterView,
		handleEnterRehearsalMode,
	} = useAnnotationHandlers({
		mode,
		presentation,
		annotations,
		history,
		setMode: state.setMode,
		setSlides: state.setSlides,
		promptKeepInkAnnotations,
		canEdit,
	});

	// ── Recovery detection ────────────────────────────────────────
	// The snapshot is offered as a real prompt now; the Version History panel is
	// no longer flung open unannounced, because "a panel appeared" never told the
	// user that unsaved changes were waiting for them.
	const recovery = useRecoveryDetection({
		filePath,
		fileName,
		dirty: state.isDirty || !!state.inlineEditingElementId,
		loading: loading || state.deckLoading,
		error,
		slideCount: slides.length,
		autosaveAllowed,
		storage,
		onOffered: onAutosaveRecovery,
		onRestore: setContent,
	});

	// Callers without a customisation store (headless building blocks) still
	// get a complete handle; their helpers drive an unobserved controller.
	const fallbackCustomizationRef = useRef<ViewerCustomizationApi | null>(null);
	const customizationApi =
		input.customizationApi ??
		(fallbackCustomizationRef.current ??= createCustomizationController().api);

	// Revision-aware acknowledgement of a Save the host persists itself (shared controller).
	const saveRevision = useSaveRevision({
		getSources: getChangeSources,
		// Not `getContent`: that one announces `onContentChange`; a host save is not an edit feed.
		serialize: async () => (await serializeSlides()) ?? new Uint8Array(0),
		ready: whenDeckLoaded,
		markClean: () => {
			history.markSaved();
			state.setIsDirty(false);
		},
		discardRecovery: input.discardRecoveryOnHostSave ?? (() => undefined),
		cloudDocument: input.cloudDocument,
	});

	// The public handle, also handed to host region renderers as `context.viewer`
	// through a stable proxy, so a re-render never counts as a context change.
	const latestHandleRef = useRef<PowerPointViewerHandle | null>(null);
	const viewerApiRef = useRef<PowerPointViewerAPI | null>(null);
	viewerApiRef.current ??= new Proxy({} as PowerPointViewerAPI, {
		get: (_target, key) =>
			(latestHandleRef.current as unknown as Record<PropertyKey, unknown> | null)?.[key],
	});

	const setLiveEnabledRef = useRef(input.setLiveEnabled);
	setLiveEnabledRef.current = input.setLiveEnabled;

	// One gated bridge per viewer, so a host can keep the object it got.
	const canMutateRef = useRef(false);
	canMutateRef.current = canEdit && canInsertElement;
	const { aiBridgeRef } = input;
	const hostAiBridgeRef = useRef<PptxAiBridge | null>(null);
	const [hostSlides] = useState(() => new HostSlides(() => aiBridgeRef.current?.getDeckLoad()));
	const getAiBridge = useCallback((): PptxAiBridge => {
		if (!hostAiBridgeRef.current) {
			if (!aiBridgeRef.current) {
				throw new Error('The viewer has not mounted yet.');
			}
			hostAiBridgeRef.current = gateHostAiBridge(
				aiBridgeRef.current,
				() => canMutateRef.current,
				hostSlides,
			);
		}
		return hostAiBridgeRef.current;
	}, [aiBridgeRef, hostSlides]);

	// ── Imperative handle ─────────────────────────────────────────
	useImperativeHandle(
		ref,
		() =>
			(latestHandleRef.current = gateViewerEdits(
				{
					...customizationApi,
					async getContent() {
						const data = await serializeSlides();
						if (data && onContentChange) {
							onContentChange(data);
						}
						return data ?? new Uint8Array(0);
					},
					goTo(index: number) {
						if (index >= 0 && index < slides.length) {
							state.setActiveSlideIndex(index);
						}
					},
					goPrev() {
						const next = activeSlideIndex - 1;
						if (next >= 0) {
							state.setActiveSlideIndex(next);
						}
					},
					goNext() {
						const next = activeSlideIndex + 1;
						if (next < slides.length) {
							state.setActiveSlideIndex(next);
						}
					},
					undo() {
						history.handleUndo();
					},
					redo() {
						history.handleRedo();
					},
					canUndo() {
						return history.canUndo;
					},
					canRedo() {
						return history.canRedo;
					},
					getZoom() {
						return zoom.scale;
					},
					setZoom(level: number) {
						zoom.setScale(clampZoomScale(level));
					},
					zoomIn() {
						zoom.handleZoomIn();
					},
					zoomOut() {
						zoom.handleZoomOut();
					},
					zoomReset() {
						zoom.handleResetZoom();
					},
					getMode() {
						return resolveReportedViewerMode(mode, canEdit);
					},
					setMode(newMode) {
						state.setMode(newMode);
					},
					getActiveSlideIndex() {
						return activeSlideIndex;
					},
					getSlideCount() {
						return slides.length;
					},
					isDirty() {
						return state.isDirty;
					},
					getSaveRevision: () => saveRevision.getRevision(),
					getSaveSnapshot: () => saveRevision.snapshot(),
					acknowledgeSave: (revision: number) => saveRevision.acknowledge(revision),
					setLiveEnabled: (isEnabled: boolean) => setLiveEnabledRef.current?.(isEnabled),
					...createDrawingControls({
						canEdit: () => canMutateRef.current,
						getTool: () => state.activeTool,
						setTool: state.setActiveTool,
						setColor: state.setDrawingColor,
						setWidth: state.setDrawingWidth,
					}),
					getAiBridge,
					getSelectedElementIds() {
						return state.effectiveSelectedIds;
					},
					selectElements(ids: string[]) {
						state.setSelectedElementIds(ids);
						state.setSelectedElementId(ids[0] ?? null);
					},
					clearSelection() {
						state.setSelectedElementIds([]);
						state.setSelectedElementId(null);
					},
					// -- Active slide (alias) --
					setActiveSlideIndex(index: number) {
						if (index >= 0 && index < slides.length) {
							state.setActiveSlideIndex(index);
						}
					},
					// -- Slide access --
					getSlides() {
						return hostSlides.slides(slides);
					},
					getSlide(index: number) {
						return hostSlides.slide(slides[index]);
					},
					getActiveSlide() {
						return hostSlides.slide(slides[activeSlideIndex]);
					},
					// -- Slide manipulation --
					addSlide(afterIndex?: number) {
						if (afterIndex === undefined) {
							editorOps.slideOps.handleAddSlide();
						} else {
							editorOps.slideOps.handleAddSlideAfter(afterIndex);
						}
					},
					deleteSlides(indexes: number[]) {
						editorOps.slideOps.handleDeleteSlides(indexes);
					},
					duplicateSlides(indexes: number[]) {
						editorOps.slideOps.handleDuplicateSlides(indexes);
					},
					moveSlide(fromIndex: number, toIndex: number) {
						editorOps.slideOps.handleMoveSlide(fromIndex, toIndex);
					},
					toggleHideSlides(indexes: number[]) {
						editorOps.slideOps.handleToggleHideSlides(indexes);
					},
					// -- Element access --
					getElements(slideIndex?: number) {
						const idx = slideIndex ?? activeSlideIndex;
						const s = slides[idx];
						return s?.elements ?? [];
					},
					getElementById(elementId: string, slideIndex?: number) {
						const idx = slideIndex ?? activeSlideIndex;
						const s = slides[idx];
						// A group member too (selected by drilling into its group), in slide
						// space like the editor shows it.
						return s ? (slideSpaceElement(s.elements, elementId) ?? undefined) : undefined;
					},
					// -- Element manipulation --
					addElement(element: PptxElement) {
						const inserted = prepareElementForInsertion(element, {
							canEdit: canEdit && canInsertElement,
							mode,
							hasActiveSlide:
								!loading && !error && Boolean(activeSlide) && !isPendingSlide(activeSlide),
							editTemplateMode: state.editTemplateMode,
						});
						if (!inserted) {
							return undefined;
						}
						editorOps.canvasHandlers.handleInlineEditCommit();
						editorOps.insertHandlers.addElement(inserted);
						editorOps.ops.applySelection(inserted.id, [inserted.id]);
						return inserted.id;
					},
					updateElements,
					updateElement(elementId: string, updates: Partial<PptxElement>) {
						editorOps.ops.updateElementById(elementId, updates);
					},
					deleteElements(elementIds: string[]) {
						state.setSelectedElementIds(elementIds);
						state.setSelectedElementId(elementIds[0] ?? null);
						editorOps.manipulation.handleDelete();
					},
					duplicateElement(elementId: string) {
						return editorOps.manipulation.duplicateElements([elementId])[0];
					},
				},
				() => canEdit,
			)),
		[
			hostSlides,
			updateElements,
			serializeSlides,
			onContentChange,
			slides,
			activeSlideIndex,
			activeSlide,
			canEdit,
			canInsertElement,
			loading,
			error,
			state,
			history,
			zoom,
			mode,
			editorOps,
			customizationApi,
			saveRevision,
			getAiBridge,
		],
	);

	// ── Notify parent callbacks ───────────────────────────────────
	useEffect(() => {
		if (onDirtyChange) {
			onDirtyChange(state.isDirty);
		}
	}, [state.isDirty, onDirtyChange]);

	useEffect(() => {
		if (onActiveSlideChange) {
			onActiveSlideChange(activeSlideIndex);
		}
	}, [activeSlideIndex, onActiveSlideChange]);

	useEffect(() => {
		state.activeSlideIndexRef.current = activeSlideIndex;
	}, [activeSlideIndex, state.activeSlideIndexRef]);

	useEffect(() => {
		if (onModeChange) {
			onModeChange(mode);
		}
	}, [mode, onModeChange]);

	useEffect(() => {
		if (onZoomChange) {
			onZoomChange(zoom.scale);
		}
	}, [zoom.scale, onZoomChange]);

	// The effective selection: a plain click sets only `selectedElementId`
	// (`selectedElementIds` is for multi-selections), so reporting the array
	// alone missed every single selection and its clearing (#368).
	useEffect(() => {
		if (onSelectionChange) {
			onSelectionChange(state.effectiveSelectedIds);
		}
	}, [state.effectiveSelectedIds, onSelectionChange]);

	useEffect(() => {
		if (onSlideCountChange) {
			onSlideCountChange(slides.length);
		}
	}, [slides.length, onSlideCountChange]);

	// The public lifecycle, not the engine's own status object. `disabled` reports as `idle`.
	useReportOnChange(autosaveStatusKind(autosaveStatus), onAutosaveStatus);
	useReportOnChange(mode === 'present', onPresentationChange);
	useReportOnChange(state.activeTool, onActiveToolChange);

	// ── Keyboard shortcuts ────────────────────────────────────────
	useKeyboardShortcutWiring({
		state,
		mode,
		canEdit,
		slides,
		activeSlide,
		ops: editorOps.ops,
		manipulation: editorOps.manipulation,
		history,
		onEnterPresentModeFromBeginning: presentation.enterPresentModeFromBeginning,
		onSetMode: handleSetMode,
		handleAddSlide: editorOps.slideOps.handleAddSlide,
		onOpenHyperlinkDialog: () => dialogs.setIsHyperlinkDialogOpen(true),
		copyFormatFromSelection: editorOps.copyFormatFromSelection,
		pasteFormatToSelection: editorOps.pasteFormatToSelection,
		onPasteSpecial: editorOps.pasteSpecial.openPasteSpecialDialog,
		customization: input.customization,
	});

	return {
		exportHandlers,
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
		hostFontFamilies: hostFonts.families,
		viewerApi: viewerApiRef.current,
		loadVersion,
		shownVersion,
	};
}
