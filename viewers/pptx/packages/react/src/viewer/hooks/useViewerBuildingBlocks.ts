import {
	alertNoticeDialog,
	createDeckReplacement,
	createSaveProgressController,
	createCloudDocumentController,
	hasNamedSaveTarget,
	NEW_WHILE_SHARED_TOAST,
	trackCollaborationSave,
	resolveCloudDocumentView,
	resolveCollaborationConfig,
	resolveCollaborationShellEditability,
	resolveBuildingBlockMode,
	describeBuildingBlockShell,
	writeBackReport,
} from 'ooxml-ui/pptx';
import type { CollabLoadOrigin } from 'ooxml-ui/pptx';
/**
 * useViewerBuildingBlocks: Composes the same state + hooks `PowerPointViewer`
 * wires internally, and maps them into flat prop objects for the standalone
 * `Toolbar` and `SlideCanvas` components.
 *
 * This lets a host assemble its own viewer shell instead of only getting the
 * bundled `<PowerPointViewer>`:
 *
 * ```tsx
 * function MyCustomViewer({ content }: { content: Uint8Array }) {
 *   const { toolbarProps, canvasProps, slidesPaneProps } = useViewerBuildingBlocks({
 *     content,
 *     canEdit: true,
 *   });
 *   return (
 *     <>
 *       <Toolbar {...toolbarProps} />
 *       <div style={{ display: 'flex' }}>
 *         <SlidesPane {...slidesPaneProps} />
 *         <SlideCanvas {...canvasProps} />
 *       </div>
 *     </>
 *   );
 * }
 * ```
 *
 * This is an additive composition, not a refactor: `PowerPointViewer` keeps
 * its own independent wiring in `ViewerToolbarSection` / `ViewerMainContent`,
 * and this hook intentionally duplicates that wiring (via
 * `useViewerBuildingBlocksState`) rather than routing `PowerPointViewer`
 * through it (a much larger, riskier change). Pieces `PowerPointViewer`
 * renders itself, dialogs, the end screen and the other presentation overlays, mobile
 * chrome, resizable panels, are out of scope here (the ink of a show is not: `SlideCanvas`
 * draws it from `canvasProps.presentationInk`); hosts that need them should
 * render `PowerPointViewer` instead. A show runs in the page: a host that wants it in full screen
 * requests that on its own element, and the show ends when the browser leaves it.
 */
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';

import { useTranslation } from '../i18n/use-translation';
import { usePackageBackedSlides } from './collaboration/usePackageBackedSlides';
import { useController } from './useController';
import { useLoadNotifications } from './useLoadNotifications';
import { buildCanvasProps } from './useViewerBuildingBlocks-canvas-props';
import { useSlidesPaneProps } from './useViewerBuildingBlocks-slides-pane-props';
import { buildToolbarProps } from './useViewerBuildingBlocks-toolbar-props';
import type {
	UseViewerBuildingBlocksInput,
	ViewerBuildingBlocksResult,
} from './useViewerBuildingBlocks-types';
import { useViewerBuildingBlocksActions } from './useViewerBuildingBlocksActions';
import { useViewerBuildingBlocksCollaboration } from './useViewerBuildingBlocksCollaboration';
import { useViewerBuildingBlocksCore } from './useViewerBuildingBlocksCore';
import { useViewerBuildingBlocksState } from './useViewerBuildingBlocksState';

export type {
	BuildingBlockRequest,
	UseViewerBuildingBlocksInput,
	ViewerBuildingBlockActions,
	ViewerBuildingBlocksResult,
} from './useViewerBuildingBlocks-types';

// ---------------------------------------------------------------------------
// Hook
// ---------------------------------------------------------------------------

export function useViewerBuildingBlocks(
	input: UseViewerBuildingBlocksInput,
): ViewerBuildingBlocksResult {
	const {
		content: incomingContent,
		canEdit: requestedCanEdit = false,
		filePath: hostFilePath,
		fileName: hostFileName,
		initialSlide,
		googleFonts,
		fonts,
		listConversionScope,
		allowExternalContent,
		limits,
		autosaveEnabled = true,
		userName,
		hiddenActions,
		handle,
		onContentChange,
		onDirtyChange,
		onActiveSlideChange,
		onModeChange,
		onActiveToolChange,
		onZoomChange,
		onSelectionChange,
		onSlideCountChange,
		onOpenSettings,
		onOpenHeaderFooter,
		onOpenShareDialog,
		onOpenLayoutGallery,
	} = input;
	const collaborationConfig = resolveCollaborationConfig(input.collaboration);
	const [collaborationReadOnly, setCollaborationReadOnly] = useState(Boolean(collaborationConfig));
	const { t } = useTranslation();

	// Local content state, synced from the incoming prop but able to diverge
	// when the built-in File ▸ Open picker loads a different deck in place
	// (mirrors PowerPointViewer's own content state).
	const [content, setContent] = useState<ArrayBuffer | Uint8Array | null>(incomingContent ?? null);
	const [loadOrigin, setLoadOrigin] = useState<CollabLoadOrigin>('bootstrap');
	// After File > New the host's file name and path belong to the replaced document.
	const documentOrigin = useMemo(() => createCloudDocumentController(), []);
	const externalSession = collaborationConfig?.externalSession;
	const trackOutput = useMemo(
		() => trackCollaborationSave(documentOrigin.track, () => externalSession?.doc),
		[documentOrigin, externalSession],
	);
	const { file, created } = useController(documentOrigin);
	const documentView = resolveCloudDocumentView(
		file,
		{
			storage: undefined,
			canEdit: requestedCanEdit,
			fileName: hostFileName,
			filePath: hostFilePath,
		},
		created,
	);
	const { fileName, filePath } = documentView;
	useEffect(() => {
		setContent(incomingContent ?? null);
		setLoadOrigin('bootstrap');
		// The host may only be handing back what `onContentChange` gave it.
		documentOrigin.hostContent(incomingContent);
	}, [incomingContent, documentOrigin]);

	// File > Open and Recent ask before unsaved changes go. These blocks save through the host.
	const openDeckRef = useRef({
		isDirty: false,
		named: false,
		root: (): HTMLElement | null => null,
	});
	const tRef = useRef(t);
	tRef.current = t;
	const deckReplacement = useMemo(
		() =>
			createDeckReplacement({
				isDirty: () => openDeckRef.current.isDirty,
				saves: createSaveProgressController(),
				dialog: () => ({ t: tRef.current, host: openDeckRef.current.root() }),
				onError: (message, openError) => console.error(message, openError),
			}),
		[],
	);
	useEffect(() => deckReplacement.loadStarted(), [content, deckReplacement]);
	const onOpenFile = useCallback(() => {
		void deckReplacement.openDevice((buffer) => {
			documentOrigin.clear();
			setLoadOrigin('user');
			setContent(buffer);
		});
	}, [deckReplacement, documentOrigin]);
	const onOpenRecentFile = useCallback(
		(key: string) => {
			void deckReplacement.openRecent(key, undefined, (bytes) => {
				documentOrigin.clear();
				setLoadOrigin('user');
				setContent(bytes);
			});
		},
		[deckReplacement, documentOrigin],
	);
	const restoreVersion = useCallback(
		(bytes: Uint8Array) => void deckReplacement.restoreVersion(bytes, setContent),
		[deckReplacement],
	);

	const core = useViewerBuildingBlocksCore({
		content,
		canEdit: requestedCanEdit,
		fitPadding: input.fitPadding,
		maxFitScale: input.maxFitScale,
		presenterSession: input.presenterSession,
	});
	const {
		state,
		mode,
		slides,
		loading,
		error,
		activeSlideIndex,
		activeSlide,
		selectedElement,
		zoom,
		history,
		presentation,
		masterPseudoSlide,
		gridSpacingPx,
		slideSectionGroups,
		viewerOptions,
	} = core;
	openDeckRef.current = {
		isDirty: state.isDirty,
		named: hasNamedSaveTarget(documentView),
		root: () => state.containerRef.current,
	};
	useLoadNotifications({
		loading,
		error,
		slideCount: slides.length,
		canvasSize: state.canvasSize,
		onLoad: deckReplacement.loaded,
		onError: undefined,
	});
	// Shared slides can arrive before their original PPTX resources finish loading.
	const canEdit = resolveCollaborationShellEditability({
		authorizedCanEdit: requestedCanEdit,
		configured: Boolean(collaborationConfig),
		readOnly: collaborationReadOnly,
		sourcePending: Boolean(content) && loading,
		sourceError: Boolean(error),
	});

	const {
		dialogs,
		loadVersion,
		canInsertElement,
		readOnlyRecommendation,
		hasModifyVerifier,
		externalContent,
		handlerRef,
		editorOps,
		exportHandlers,
		printHandlers,
		propertyHandlers,
		handleSetMode,
		showKeepAnnotationsDialog,
		handleKeepAnnotations,
		handleDiscardAnnotations,
		handleEnterPresenterView,
		handleEnterRehearsalMode,
		autosaveStatus,
		releaseDocument,
		hostFontFamilies,
		viewPreferencesSync,
	} = useViewerBuildingBlocksState({
		core,
		content,
		canEdit,
		sharedSession: Boolean(collaborationConfig),
		filePath,
		cloudDocument: documentOrigin,
		trackOutput,
		initialSlide,
		googleFonts,
		fonts,
		listConversionScope,
		allowExternalContent,
		limits,
		autosaveEnabled,
		userName,
		handle,
		setContent,
		restoreVersion,
		onContentChange,
		onDirtyChange,
		onActiveSlideChange,
		onModeChange,
		onActiveToolChange,
		onZoomChange,
		onSelectionChange,
		onSlideCountChange,
	});

	// ── Map hook outputs into flat component props ───────────────────────
	const { collaboration, overlay } = useViewerBuildingBlocksCollaboration({
		core,
		config: collaborationConfig,
		handlerRef,
		content,
		loadOrigin,
		loadVersion,
		embedFonts: dialogs.embedFontsEnabled,
		onReadOnlyChange: setCollaborationReadOnly,
	});
	const blockActions = useViewerBuildingBlocksActions({
		state,
		canEdit,
		canInsert: canInsertElement,
		mode,
		slides,
		activeSlide,
		activeSlideIndex,
		dialogs,
		editorOps,
		history,
		handlerRef,
		propertyHandlers,
		content,
		readOnlyRecommendation,
		hasModifyVerifier,
		presentation,
		onRequest: input.onRequest,
		fileLimits: input.fileLimits,
	});
	const toolbarProps = buildToolbarProps({
		loadPicture: (path) => handlerRef.current?.getImageData(path) ?? Promise.resolve(undefined),
		loadPicturePart: (path) =>
			handlerRef.current?.getMediaArrayBuffer(path) ?? Promise.resolve(undefined),
		mode,
		canEdit,
		state,
		selectedElement,
		activeSlide,
		zoom,
		history,
		findReplace: editorOps.findReplace,
		manipulation: editorOps.manipulation,
		insertHandlers: editorOps.insertHandlers,
		exportHandlers,
		printHandlers,
		propertyHandlers,
		dialogs,
		activeSlideIndex,
		slideOps: editorOps.slideOps,
		ops: editorOps.ops,
		onSetMode: handleSetMode,
		onEnterPresenterView: handleEnterPresenterView,
		onEnterRehearsalMode: handleEnterRehearsalMode,
		onOpenSettings,
		onOpenHeaderFooter,
		onOpenShareDialog,
		onNewPresentation: (templateId, swap) => {
			if (input.onNewFile) {
				input.onNewFile(templateId);
				return;
			}
			// The new slides would replace those of everyone in the session. The blocks draw no
			// notice stack, so a dialog says so.
			if (collaborationConfig) {
				void alertNoticeDialog(t(NEW_WHILE_SHARED_TOAST.messageKey), {
					t,
					host: openDeckRef.current.root(),
				});
				return;
			}
			const startNew = () =>
				documentOrigin.startNew({ fileName: hostFileName, filePath: hostFilePath });
			void deckReplacement.create({
				templateId,
				opensAsFile: () => openDeckRef.current.named,
				undoable: true,
				swap: () => {
					// First: the old document's autosave still has to see the old slides.
					releaseDocument();
					startNew();
					swap();
				},
				load: (bytes) => {
					releaseDocument(true);
					startNew();
					setLoadOrigin('user');
					setContent(bytes);
				},
			});
		},
		onOpenFile,
		onOpenRecentFile,
		fileName,
		autosaveStatus,
		autosaveEnabled,
		hiddenActions,
		viewPreferencesSync,
		onOpenImagePicker: blockActions.requestImagePicker,
		onOpenMediaPicker: blockActions.requestMediaPicker,
		onApplyLayout: blockActions.applyLayout,
		onResetSlide: blockActions.resetSlide,
		loadLayoutPreviews: blockActions.loadLayoutPreviews,
	});
	// The font pickers offer the host `fonts` (the Custom fonts pane is the host's own here).
	if (hostFontFamilies.length) {
		toolbarProps.customFontFamilies = hostFontFamilies;
	}

	const displaySlides = usePackageBackedSlides(
		slides,
		collaborationConfig?.externalSession &&
			collaborationConfig.packageBackedMedia &&
			!loading &&
			!error
			? handlerRef.current
			: null,
	);
	const canvasProps = buildCanvasProps({
		mode,
		canEdit,
		slides: displaySlides,
		activeSlide: displaySlides[activeSlideIndex] ?? activeSlide,
		masterPseudoSlide,
		templateElements: state.templateElements,
		canvasSize: state.stageSize,
		activeSlideIndex,
		gridSpacingPx,
		zoom,
		state,
		selectedElement,
		canvasHandlers: editorOps.canvasHandlers,
		insertHandlers: editorOps.insertHandlers,
		tableOps: editorOps.tableOps,
		presentation,
		findResults: editorOps.findReplace.findResults,
		findResultIndex: editorOps.findReplace.findResultIndex,
		viewerOptions,
		t,
	});

	canvasProps.collaborationOverlay = overlay;
	// The pen of a show and the question about its ink, which the canvas draws.
	if (mode === 'present') {
		canvasProps.presentationInk = {
			annotations: core.annotations,
			presentation,
			totalSlides: slides.length,
			asking: showKeepAnnotationsDialog,
			onKeep: handleKeepAnnotations,
			onDiscard: handleDiscardAnnotations,
			onEndShow: () => handleSetMode('edit'),
		};
	}
	canvasProps.onElementRenderError = input.onElementRenderError;
	canvasProps.linkedContent = externalContent.allowed;
	const slidesPaneProps = useSlidesPaneProps({
		state,
		slides: displaySlides,
		canEdit,
		activeSlideIndex,
		slideSectionGroups,
		slideOps: editorOps.slideOps,
		sectionOps: editorOps.sectionOps,
		recordedTimings: presentation.recordedTimings,
		onOpenLayoutGallery,
	});
	slidesPaneProps.onElementRenderError = input.onElementRenderError;
	slidesPaneProps.linkedContent = externalContent.allowed;
	// The same shell (projection and shared state) every binding hands its custom chrome.
	const { shellState, collaborationState } = useMemo(
		() =>
			describeBuildingBlockShell({
				shell: {
					authorizedCanEdit: requestedCanEdit,
					configured: Boolean(collaborationConfig),
					readOnly: collaborationReadOnly,
					sourcePending: Boolean(content) && loading,
					sourceError: Boolean(error),
					status: collaboration?.status ?? 'disconnected',
					failure: collaboration?.failure ?? null,
					remoteUsers: collaboration?.remoteUsers ?? [],
				},
				collaboration: {
					active: Boolean(collaboration?.config),
					roomId: collaboration?.config.roomId,
					status: collaboration?.status ?? 'disconnected',
					synced: collaboration?.synced ?? false,
					clientId: collaboration?.clientId,
					userName: collaboration?.config.userName,
					userColor: collaboration?.config.userColor,
					remoteUsers: collaboration?.remoteUsers ?? [],
					writeBack: writeBackReport(collaboration?.config, collaboration?.writeBack),
				},
			}),
		[
			requestedCanEdit,
			collaborationConfig,
			collaborationReadOnly,
			content,
			loading,
			error,
			collaboration?.status,
			collaboration?.failure,
			collaboration?.remoteUsers,
			collaboration?.config,
			collaboration?.synced,
			collaboration?.clientId,
			collaboration?.writeBack,
		],
	);
	return {
		toolbarProps,
		canvasProps,
		slidesPaneProps,
		// The effective mode: `preview` while the blocks may not edit, as in every binding.
		mode: resolveBuildingBlockMode(mode, canEdit),
		loading,
		error,
		autosaveStatus,
		collaboration,
		shellState,
		collaborationState,
		externalContent,
		// Read last, so action groups registered by the hooks above are included.
		actions: blockActions.session.actions(),
	};
}
