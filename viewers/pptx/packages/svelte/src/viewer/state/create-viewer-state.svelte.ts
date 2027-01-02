import {
	isPendingSlide,
	EMPTY_RESOLVED_CUSTOMIZATION,
	isEditingAllowed,
	buildFieldSubstitutionContext,
	createCloudDocumentController,
	createDeckReplacement,
	trackCollaborationSave,
	createSaveProgressController,
	clearClosedAutosaveSnapshot,
	deleteAutosaveSnapshot,
	documentWithoutFile,
	isCopyBetweenWindowsAllowed,
	isFeatureEnabled,
	readSlideShowOption,
	resolve3DRenderingFlags,
	resolveImageResolutionScale,
	resolvePdfExportSettings,
	resolveSlideSizeSelection,
	SAVE_FAILED_TOAST,
	isSaveCancelled,
	saveFailureMessage,
	tableStyleSaveOptions,
	masterViewPageSize,
} from 'ooxml-ui/pptx';
import type { CanvasSize, CloudOpenedFile, FieldSubstitutionContext } from 'ooxml-ui/pptx';
import type { PptxSaveFormat } from 'pptx-viewer-core';
import { untrack } from 'svelte';

import { provideTranslator } from '../../i18n/context';
import { provideChartFormat } from '../editor/chart-format-state.svelte';
import { createDeckApi } from '../editor/deck-api';
import type { DeckApi } from '../editor/deck-api';
import { createEditingApi } from '../editor/editing-api';
import { serializeEditorState } from '../editor/editor-document-lifecycle';
import { absorbArrivedSlides } from '../editor/editor-progressive';
import { EditorState } from '../editor/editor-state.svelte';
import { createExportingApi } from '../export/exporting-api';
import type { PresentationController } from '../presentation';
import { useAiCluster } from './create-viewer-state-ai.svelte';
import { useCollabCluster } from './create-viewer-state-collab.svelte';
import { useViewerDerived } from './create-viewer-state-derived.svelte';
import { useEditorUiCluster } from './create-viewer-state-editor-ui.svelte';
import { buildExportNotesCluster } from './create-viewer-state-export-notes.svelte';
import { usePresentationCluster } from './create-viewer-state-presentation.svelte';
import { usePresenterCluster } from './create-viewer-state-presenter.svelte';
import type { CreateViewerStateOptions, ViewerStateBag } from './create-viewer-state-types';
import { ExternalContentState } from './external-content.svelte';
import { provideFieldContext } from './field-context';
import { createInspectorDeckActions, provideInspectorDeck } from './inspector-deck';
import { provideLinkedContent } from './linked-content';
import { useLiveDocument } from './live-document.svelte';
import { useLiveShow } from './live-show.svelte';
import { createNewPresentation, createOpenFile, createOpenRecentFile } from './open-file';
import { PresentationLoader } from './presentation-loader.svelte';
import { runQuickAccessCommand } from './quick-access-commands';
import { provideRenderContext, renderContextSourceFor } from './render-context';
import { provideRendering3DFlags } from './rendering-3d-flags-context';
import { providePlayNarrations, provideShowMediaControls } from './show-media-controls';
import { provideTableCellSelection } from './table-cell-selection-context';
import { provideViewerCloudFiles } from './viewer-cloud-files-context';
import { ViewerState } from './viewer-state.svelte';
import { provideViewerStorage } from './viewer-storage-context';

/**
 * Builds every reactive controller the ribbon, toolbar, and slide canvas
 * need. This is `PowerPointViewer.svelte`'s entire construction block,
 * extracted so that SFC stays thin composition and so a host can build its
 * own viewer shell out of `Ribbon` / `ViewerToolbar` / the state classes
 * without pulling in the whole `PowerPointViewer` component.
 *
 * MUST be called synchronously from a `.svelte` component's own script body
 * (top level, not inside a callback or after an `await`): it registers
 * `onMount` / `onDestroy` hooks and Svelte context (`setContext`) via
 * `provideTranslator` / `provideRendering3DFlags` / `provideRenderContext` /
 * `provideInspectorDeck` / `provideFieldContext` (plus more inside the
 * clusters), all of which require an active component-initialisation
 * context. Svelte's lifecycle context stays active for the whole synchronous
 * execution of a component's script, not just its top-level statements, so
 * calling this from a component's script works exactly like inlining the
 * same code would.
 *
 * Construction is split across the `create-viewer-state-*.svelte.ts` helpers
 * purely to stay under the repo's file-size budget; the ORDER they are
 * invoked in below mirrors the original inline code (later clusters close
 * over earlier ones), with one deliberate reordering: the collaboration
 * cluster is built right after `editor` (it doesn't need the editing-chrome
 * cluster), which lets `controller` close over the real `collab.setCursor`
 * instead of a forward reference.
 *
 * Call the returned `destroy()` from the host component's own `onDestroy`.
 */
export function createViewerState(options: CreateViewerStateOptions): ViewerStateBag {
	provideTranslator(options.t);
	const getCustomization = () => options.getCustomization?.() ?? EMPTY_RESOLVED_CUSTOMIZATION;

	// The live editable flag. Seeded from the host prop, but writable, because
	// an AI edit and `deck.setMode()` both have to flip editing without waiting
	// for the host to re-render.
	let editable = $state(false);
	$effect(() => {
		editable = options.getEditable();
	});
	const setEditable = (next: boolean): void => {
		editable = next;
	};
	// Trust Center > "Open presentations in Protected View" ANDs onto the raw
	// flag continuously (a live gate, not a one-shot "block on load"), unless
	// the user has lifted it via the banner's "Enable Editing" button for the
	// CURRENT document (`protectedViewDismissed`, reset on every new load
	// below); the option itself is the other way back, since unchecking it
	// re-enables editing immediately instead of only taking effect on the next
	// load. `editorUi` is a forward reference (assigned a few lines below, like
	// `getOptionsIntervalSeconds` elsewhere in this file); safe because this
	// closure is only ever CALLED later, once construction below has completed.
	let protectedViewDismissed = $state(false);
	/** The bytes of the last presentation File > New opened like a file. */
	let createdSource: Uint8Array | null = null;
	const getEditable = (): boolean =>
		editable &&
		isEditingAllowed(getCustomization()) &&
		(!editorUi.optionsState.options.trust.openInProtectedView || protectedViewDismissed);
	const isProtectedViewActive = (): boolean =>
		editable && editorUi.optionsState.options.trust.openInProtectedView && !protectedViewDismissed;
	const enableEditing = (): void => {
		protectedViewDismissed = true;
	};

	const loader = new PresentationLoader();
	provideRenderContext(renderContextSourceFor(loader));
	const viewer = new ViewerState();
	// The `use*Cluster` helpers below are named after this codebase's
	// pre-existing Svelte `$effect`-registering-function convention (e.g.
	// `useViewerEffects`), not React hooks; oxlint's `react-hooks` plugin
	// applies its naming heuristic regardless, so it's suppressed per call.
	// oxlint-disable-next-line react-hooks/rules-of-hooks
	const presenter = usePresenterCluster({
		viewer,
		options,
		showEndOfShow: () => presentationCluster.presentation.showEndOfShow(),
		loadAudienceDeck: (bytes) => loader.load(bytes, 'bootstrap'),
		getLive: () => live.controller,
	});

	let contentChangeWaits = false;
	const editor = new EditorState({
		acceptSlides: (current, next) => loader.acceptSlides(current, next),
		whenDeckLoaded: () => loader.whenDeckLoaded(),
		progressiveDeck: () => loader.progressiveDeck(),
		getCurrent: () => viewer.current,
		showSlide: (index) => viewer.goToWithSelection(index),
		enterInlineEdit: (id) => editorUi.controller.enterInlineEdit(id),
		getAuthorName: () => options.getAuthorName?.(),
		getListConversionScope: () => options.getListConversionScope?.(),
		getHandler: () => loader.handler,
		translate: (key) => options.t(key),
		onNotice: (toast) => editorUi.compatToasts.notify(toast),
		getPasteRoot: () => options.getRootEl(),
		isBetweenWindows: () => isCopyBetweenWindowsAllowed(options.getCustomization?.()),
		setHandler: (handler, keepPrevious, data) => loader.adoptHandler(handler, keepPrevious, data),
		onPartsImported: (parts) => loader.adoptImportedParts(parts),
		onTableStylesChange: (styles) => loader.changeTableStyles(styles),
		// Design > Slide Size. The EMU state wins wherever it still agrees with
		// the pixel canvas (a pixel round-trip would cost Ledger its preset
		// identity); once the raw W/H inputs disagree, the pixels win.
		getSlideSize: () =>
			resolveSlideSizeSelection({ current: loader.slideSize, canvas: loader.canvasSize }).size,
		// Home > Arrange: a lone element aligns to the slide, so the arrange
		// controller needs the pixel canvas.
		// Arrange aligns to the page being edited: the notes page in Notes and Handout Master.
		getCanvasSize: (): CanvasSize =>
			masterViewPageSize(editor.masterViewTarget?.tab ?? 'slides', {
				slide: loader.canvasSize,
				notes: loader.notesCanvasSize,
			}),
		// Design > Slide Size > Number slides from.
		getFirstSlideNumber: () => loader.firstSlideNumber,
		// Table style DEFINITION editor edits, folded back into
		// `ppt/tableStyles.xml` on every save (`saveEditorState`).
		getTableStyleOptions: () =>
			tableStyleSaveOptions({
				tableStyleMap: loader.tableStyleMap,
				tableStylesDefaultId: loader.tableStylesDefaultId,
				tableStylesToDelete: loader.tableStylesToDelete,
			}),
		onCorePropertiesChange: (updates) => options.onpropertieschange?.(updates),
		// Undo and Redo of a theme pick: the primary theme part's loaded name, and the theme put back
		// published to the loader the way a gallery pick's theme is (`onthemechange`).
		getThemeOptions: () => loader.themeOptions,
		onThemeRestored: (theme) => {
			loader.presentationTheme = theme;
			loader.colorScheme = theme.colorScheme;
		},
		onChange: () => {
			viewer.setSlideCount(editor.slides.length);
			options.onchange?.();
			const oncontentchange = options.oncontentchange;
			if (oncontentchange) {
				if (contentChangeWaits) {
					return;
				}
				const waiting = loader.whenDeckLoaded();
				// While the rest of the deck parses or a macro runs, any number of edits make one serialisation.
				contentChangeWaits = Boolean(waiting);
				const bytes = waiting
					? waiting.then(
							() => {
								contentChangeWaits = false;
								return serializeEditorState(editor);
							},
							() => {
								// The load reported its own failure, or another deck was opened.
								contentChangeWaits = false;
								return undefined;
							},
						)
					: serializeEditorState(editor);
				void bytes.then(
					(content) => content && oncontentchange(content),
					(error: unknown) =>
						options.onerror?.(error instanceof Error ? error.message : String(error)),
				);
			}
		},
	});
	// Deck-level inspector actions (Properties tab, no selection), via context.
	provideInspectorDeck(createInspectorDeckActions({ loader, editor }));
	// The canvas table-cell range, so `TableView` can ring the selected block.
	// A getter, not a snapshot: the reads stay live against the runes state.
	provideTableCellSelection((elementId, row, col) =>
		editor.tableCells.contains(elementId, row, col),
	);

	// oxlint-disable-next-line react-hooks/rules-of-hooks
	const collabCluster = useCollabCluster({
		loader,
		viewer,
		editor,
		options,
		getEditable,
		// Forward reference (like `getScale` below): the options cluster is built
		// after this one, and the cadence is only read when a save is scheduled.
		getOptionsIntervalSeconds: () => editorUi.optionsState.autosaveIntervalSeconds,
		// Forward reference too: read only when a snapshot is written.
		getInlineEditingId: () => editorUi.controller.editingId,
		notify: (toast) => editorUi.compatToasts.notify(toast),
	});
	// `.current` is filled in once `deck` is constructed below. The keyboard
	// shortcut that needs it (Ctrl+M) is only ever invoked on a real key press,
	// long after this module has finished running, so the forward reference
	// (a box, not a reassigned `let`, so this binding itself stays `const`) is
	// safe.
	const deckApi: { current?: DeckApi } = {};
	// `.current` is filled in once `presentationCluster` is constructed below,
	// for the same reason as `deckApi` above: `usePresentationCluster` needs
	// this cluster's own `parityUi`/`controller` outputs, so it must be built
	// AFTER this cluster, but a zoom tile's click handler (registered here)
	// only ever fires long after both exist.
	const presentationApi: { current?: PresentationController } = {};
	// oxlint-disable-next-line react-hooks/rules-of-hooks
	const editorUi = useEditorUiCluster({
		loader,
		editor,
		viewer,
		collab: collabCluster.collab,
		autosave: collabCluster.autosaveCtl,
		options,
		getScale: () => derived.scale,
		getEditable: () => collabCluster.shellState.canEdit,
		// A newly opened document is protected again even if the previous one
		// was unlocked via "Enable Editing" this session.
		onNewDocumentLoaded: () => {
			// A presentation the user just created has nothing to protect from.
			protectedViewDismissed = createdSource !== null && loader.source === createdSource;
		},
		// The RAW preference, not the host-gated effective value: the options store
		// persists what the user chose, and a host shipping `autosave={false}`
		// must not rewrite that choice for every other host.
		getAutosaveEnabled: () => collabCluster.autosavePreference,
		setAutosaveEnabled: collabCluster.setAutosaveFlag,
		// Ctrl+M inserts after the slide on screen and shows the new one, as the ribbon's New Slide
		// does (the API's own default is the end of the deck).
		newSlide: () => deckApi.current?.addSlide(deckApi.current.getActiveSlideIndex()),
		getPresentation: () => presentationApi.current,
	});

	loader.getLoadOptions = () => ({
		// The model keeps linked web content as deck content (saves, undo, collaboration); what is
		// fetched is decided where it is drawn (`externalContent.allowed`).
		allowExternalImages: true,
		// Host load limits, read per load (unset keeps the core defaults).
		limits: options.getLimits?.(),
	});
	const externalContent = new ExternalContentState({
		getLoadCount: () => loader.loadCount,
		getHost: () => options.getAllowExternalContent?.(),
		getOptions: () => editorUi.optionsState.options,
		getContent: () => [editor.slides, editor.templateElementsBySlideId, loader.tableStyleMap],
	});
	provideLinkedContent(() => externalContent.allowed);
	provideShowMediaControls(() =>
		readSlideShowOption(editor.presentationProperties, 'mediaControls'),
	);
	providePlayNarrations(() => readSlideShowOption(editor.presentationProperties, 'playNarrations'));
	loader.translate = (key, params) => options.t(key, params);
	loader.getPreviewOptions = () => ({
		getRoot: options.getRootEl,
		translate: options.t,
		initialSlide: options.getInitialSlide() || undefined,
	});
	loader.earlyOpen = {
		allowed: () => !options.collaboration && !collabCluster.collab.active,
		isBusy: () =>
			editor.interactionActive ||
			editor.deckStyleHeld ||
			editorUi.controller.hasActivePointerInteraction(),
		isEdited: () => editor.dirty || Boolean(editorUi.controller.editingId),
		copy: () => ({
			slides: editor.renderedSlides,
			settings: {
				sections: editor.sections,
				customShows: editor.presentationMetadata.customShows,
				headerFooter: editor.presentationMetadata.headerFooter,
				presentationProperties: editor.presentationMetadata.presentationProperties,
				viewProperties: editor.viewProperties,
				coreProperties: editor.coreProperties,
				appProperties: editor.appProperties,
				customProperties: editor.customProperties,
			},
			intent: editor.saveIntent(),
			sourceName: options.getFileName?.() ?? options.getFilePath(),
			storage: options.getStorage?.(),
		}),
		incomplete: (message) => options.onerror?.(message),
		sessionRecovery: () => collabCluster.autosaveActive && !options.getStorage?.(),
		recovered: () => {
			editor.dirty = true;
		},
		partialLoad: (state) => {
			if (state === 'editable') {
				replacement.editable(!options.getStorage?.());
			}
			options.onpartialload?.(state);
		},
		abandoned: () => editor.setSlides([]),
		absorb: (rewrite, assets, whole) => absorbArrivedSlides(editor, loader, rewrite, assets, whole),
	};
	loader.getGoogleFonts = () => editorUi.getGoogleFonts();
	loader.hostFonts = options.hostFonts?.controller;
	editor.getHostFontFamilies = () => options.hostFonts?.families ?? [];

	// Each 3D opt-in flag ANDs the host's own prop with Options > Advanced >
	// "Disable 3D rendering" (see `resolve3DRenderingFlags`), so a viewer user
	// can force flat 2D even in a deck the host enabled 3D for. Getter closures
	// (not snapshots), like every other field here, so `editorUi.optionsState`
	// -- built just above, hence the 3D provides live below it rather than at
	// the top with the rest -- stays live for consumers.
	const getEffective3D = () =>
		resolve3DRenderingFlags(
			{
				smartArt3D: options.getSmartArt3D(),
				surfaceChart3D: options.getSurfaceChart3D(),
				barChart3D: options.getBarChart3D(),
				lineChart3D: options.getLineChart3D(),
				areaChart3D: options.getAreaChart3D(),
				pieChart3D: options.getPieChart3D(),
			},
			editorUi.optionsState.options,
		);
	provideRendering3DFlags(getEffective3D);
	provideChartFormat(editor.chartFormat);

	// oxlint-disable-next-line react-hooks/rules-of-hooks
	const ai = useAiCluster({
		loader,
		viewer,
		editor,
		collab: collabCluster.collab,
		options,
		setEditable,
	});
	// oxlint-disable-next-line react-hooks/rules-of-hooks
	const derived = useViewerDerived({
		loader,
		viewer,
		editor,
		collab: collabCluster.collab,
		options,
		getEditable: () => collabCluster.shellState.canEdit,
	});

	/**
	 * Deck-level OOXML field-substitution context (date/time, header/footer,
	 * document properties, plus the active slide's number and title) so field
	 * runs render their display text instead of the authored placeholder
	 * ("Slide #"). Each `SlideStage` re-points the per-slide parts at its own
	 * slide, and the off-screen export stage is seeded with the same source.
	 */
	function fieldContext(): FieldSubstitutionContext {
		return buildFieldSubstitutionContext({
			headerFooter: editor.headerFooter,
			customProperties: editor.customProperties,
			slide: derived.activeSlide,
			firstSlideNumber: loader.firstSlideNumber,
		});
	}
	// A getter closure (not a snapshot) keeps the runes reads live for consumers.
	provideFieldContext(fieldContext);

	// oxlint-disable-next-line react-hooks/rules-of-hooks
	const presentationCluster = usePresentationCluster({
		editor,
		viewer,
		loader,
		parityUi: editorUi.parityUi,
		controller: editorUi.controller,
		presenterSession: presenter.presenterSession,
		optionsState: editorUi.optionsState,
		t: options.t,
		getEditingActive: () => derived.editingActive,
		getStageHolderEl: options.getStageHolderEl,
		getRootEl: options.getRootEl,
		isPresenterView: () => presenter.presenterMode,
		endPresenterShow: () => presenter.endPresenterShow(),
		getCustomization,
		isPresentModeEnabled: () => isFeatureEnabled(getCustomization(), 'presentMode'),
		getLinkedContentAllowed: () => externalContent.allowed,
	});
	presentationApi.current = presentationCluster.presentation;

	const exportNotes = buildExportNotesCluster({
		editor,
		loader,
		viewer,
		t: options.t,
		getSmartArt3D: options.getSmartArt3D,
		getSurfaceChart3D: options.getSurfaceChart3D,
		getBarChart3D: options.getBarChart3D,
		getLineChart3D: options.getLineChart3D,
		getAreaChart3D: options.getAreaChart3D,
		getPieChart3D: options.getPieChart3D,
		getImageResolutionScale: () => resolveImageResolutionScale(editorUi.optionsState.options),
		getIncludeHiddenSlides: () => editorUi.optionsState.options.advanced.printHiddenSlides,
		getPrintHighQuality: () => editorUi.optionsState.options.advanced.printHighQuality,
		getPdfExportSettings: () => resolvePdfExportSettings(editorUi.optionsState.options),
		getRootEl: options.getRootEl,
		getEditable,
		getFieldContext: fieldContext,
		getLinkedContentAllowed: () => externalContent.allowed,
		getFileName: () => options.getFileName?.(),
		onnotesupdate: options.onnotesupdate,
		notify: (toast) => editorUi.compatToasts.notify(toast),
		dismissNotice: (id) => editorUi.compatToasts.dismiss(id),
		onpdfexportreport: (result) => options.onpdfexportreport?.(result),
		getHostFonts: () => options.hostFonts?.controller,
	});

	// File > Open > Recent and the cache sweep list the HOST's store even while a cloud file
	// (with its own storage) is open.
	const getHostStorage = () => (options.getHostStorage ?? options.getStorage)?.();
	provideViewerStorage(getHostStorage);
	// File > Open > a cloud place: the file's storage, name and edit right apply from now on (the
	// option getters resolve through `cloudDocument`), and its bytes load like any open.
	const cloudDocument = options.cloudDocument ?? createCloudDocumentController();
	const saveProgress = options.saveProgress ?? createSaveProgressController();
	// File > New, Open, Recent and the cloud places: whether to ask, and what still applies.
	// What others store in the open file is shown as it arrives, when its storage has `live`.
	// oxlint-disable-next-line react-hooks/rules-of-hooks
	const live = useLiveDocument({
		loader,
		editor,
		viewer,
		root: () => options.getRootEl() ?? null,
		view: () => ({
			storage: options.getLiveStorage?.(),
			fileName: options.getFileName?.(),
			isNew: documentWithoutFile(cloudDocument.getSnapshot()) !== undefined,
			isShared: Boolean(options.collaboration) || collabCluster.collab.active,
			isProtected: editor.passwordProtected,
			canEdit: collabCluster.shellState.canEdit && !editorUi.readOnlyRec.locked,
			isEnabled: collabCluster.autosavePreference,
		}),
		saved: () => {
			editor.dirty = false;
			collabCluster.autosaveCtl.markSaved();
			discardRecovery();
		},
		isBusy: () =>
			editor.interactionActive ||
			editor.deckStyleHeld ||
			editor.cropOps.active ||
			editorUi.controller.editingId !== null ||
			editorUi.controller.hasActivePointerInteraction() ||
			editorUi.parityUi.rehearse.active,
		options: () => editorUi.optionsState.store,
		documents: cloudDocument,
		translate: (key) => options.t(key),
		notify: (toast) => editorUi.compatToasts.notify(toast),
		onStatus: (status) => options.onlivestatus?.(status),
	});
	// oxlint-disable-next-line react-hooks/rules-of-hooks
	useLiveShow({
		live: live.controller,
		viewer,
		editor,
		presenter,
		presentation: presentationCluster.presentation,
		annotations: editorUi.parityUi.annotations,
		getRootEl: options.getRootEl,
	});
	/** The AutoSave switch: with a live file it turns its live changes on and off, too. */
	function setAutosaveEnabled(enabled: boolean): void {
		if (live.controller.isLive() && !collabCluster.autosaveToggleAvailable) {
			// The host allows no recovery copies, which says nothing about live changes.
			collabCluster.setAutosaveFlag(enabled);
			options.onautosavetoggle?.(enabled);
			return;
		}
		collabCluster.setAutosaveEnabled(enabled);
	}
	const replacement = createDeckReplacement({
		live: live.controller,
		isDirty: () => editor.dirty,
		saves: saveProgress,
		dialog: () => ({ t: options.t, host: options.getRootEl() }),
		onError: (message) => options.onerror?.(message),
		stored: {
			load: (bytes) => loader.load(bytes),
			slide: () => viewer.current,
			goTo: (index) => viewer.goTo(index),
			isShared: () => collabCluster.collab.active,
			documents: cloudDocument,
		},
	});
	loader.onLoadStarted = replacement.loadStarted;
	loader.onLoaded = replacement.loaded;
	const openCloudFile = (file: CloudOpenedFile): void => {
		void replacement.open({
			read: () => file,
			load: () => {
				cloudDocument.open(file);
				return loader.load(file.bytes);
			},
		});
	};
	provideViewerCloudFiles(() => ({
		providers: options.getFileProviders?.() ?? [],
		open: openCloudFile,
	}));
	editor.getExternalCollaborationDoc = () =>
		collabCluster.collab.activeCollaboration?.externalSession?.doc;
	editor.trackOutput = trackCollaborationSave(
		cloudDocument.track,
		editor.getExternalCollaborationDoc,
	);
	// A host content change replaces the cloud document (the first read is a no-op clear), unless
	// the host only hands back what `oncontentchange` gave it.
	const hostSource = $derived(options.getSource());
	$effect(() => {
		const source = hostSource;
		untrack(() => cloudDocument.hostContent(source));
	});
	function discardRecovery(): void {
		const filePath = options.getFilePath();
		if (filePath && editorUi.optionsState.shouldDiscardAutosaveOnSave) {
			void deleteAutosaveSnapshot(filePath, options.getStorage?.(), 'owned').catch(() => {
				// The save succeeded; recovery cleanup is best-effort here.
			});
		}
	}
	const rawEditingApi = createEditingApi(
		editor,
		() => options.getStorage?.(),
		() => collabCluster.autosaveCtl.markSaved(),
		discardRecovery,
		() => options.getFileName?.() ?? options.getFilePath() ?? undefined,
		(format) => afterSuccessfulSave(format),
		(toast) => editorUi.compatToasts.notify(toast),
		cloudDocument,
		replacement,
	);
	// Options > Accessibility > "feedback with sound", and Options > Save >
	// "keep the last AutoRecover version": once a `.pptx` Save/Save-As download
	// actually lands, play the completion cue and, unless the user asked to
	// keep it, discard the crash-recovery snapshot for this file (the real
	// file on disk already has the work).
	const afterSuccessfulSave = (format: PptxSaveFormat): void => {
		editorUi.optionsState.playFeedback();
		if (format === 'pptx') {
			discardRecovery();
		}
	};
	const reportSaveFailure = (format: PptxSaveFormat, error: unknown): void => {
		if (isSaveCancelled(error)) return;
		console.error(`[PowerPointViewer] Save as .${format} failed:`, error);
		options.onerror?.(saveFailureMessage(error));
		editorUi.compatToasts.notify(SAVE_FAILED_TOAST);
	};
	const editingApi = {
		...rawEditingApi,
		save: async (format?: PptxSaveFormat) => {
			const bytes = await rawEditingApi.save(format);
			afterSuccessfulSave(format ?? 'pptx');
			return bytes;
		},
		// A failed Save / Save As (serialising, or the host's storage rejected) is reported to the
		// host's `onerror` and shown as the save-failed notice; it never rejects into the chrome.
		downloadAs: async (format: PptxSaveFormat, fileName?: string) => {
			try {
				await rawEditingApi.downloadAs(format, fileName);
			} catch (error) {
				reportSaveFailure(format, error);
				return;
			}
		},
		downloadPptx: async (fileName?: string) => {
			try {
				await rawEditingApi.downloadPptx(fileName);
			} catch (error) {
				reportSaveFailure('pptx', error);
				return;
			}
		},
	};
	const exportingApi = createExportingApi(exportNotes.exportWiring.controller, () =>
		loader.whenDeckLoaded(),
	);
	const deck = createDeckApi({
		editor,
		viewer,
		getZoomPercent: () => derived.effectivePercent,
		getMode: () => derived.viewerMode,
		canEdit: () => getEditable() && !editorUi.readOnlyRec.locked,
		isLoaded: () =>
			!loader.loading && !loader.error && !isPendingSlide(editor.slides[viewer.current]),
		hasActivePointerInteraction: () => editorUi.controller.hasActivePointerInteraction(),
		commitPendingText: () =>
			options.getRootEl()?.querySelector<HTMLElement>('[data-inline-editor]')?.blur(),
		toggleFullscreen: presentationCluster.onFullscreenToggle,
		setEditable,
		aiBridge: ai.bridge,
	});
	deckApi.current = deck;

	// File > Options > Save > "cache retention": a one-time sweep per mount is
	// enough, since a fresh snapshot only ever lands with a fresh timestamp.
	// With a host recovery store it sweeps that store, only when it lists its copies.
	editorUi.optionsState.bindStorage(getHostStorage);
	void editorUi.optionsState.pruneExpiredCache().catch(() => {
		// Best-effort background maintenance; a blocked store skips it.
	});

	// File > Options > Save > "clear cache on close": wipe recovery snapshots
	// when the tab closes/navigates away, and when this viewer is destroyed.
	function clearCacheOnUnload(event?: PageTransitionEvent): void {
		if (!event?.persisted && editorUi.optionsState.shouldClearCacheOnClose) {
			clearClosedAutosaveSnapshot(options.getFilePath(), options.getStorage?.());
		}
	}
	if (typeof window !== 'undefined') {
		window.addEventListener('pagehide', clearCacheOnUnload);
	}

	function destroy(): void {
		if (typeof window !== 'undefined') {
			window.removeEventListener('pagehide', clearCacheOnUnload);
		}
		clearCacheOnUnload();
		editor.smartArtLayout.cancel();
		editorUi.controller.destroy();
		collabCluster.collab.stop();
		exportNotes.exportWiring.destroy();
		loader.dispose();
	}

	return {
		loader,
		viewer,
		editor,
		controller: editorUi.controller,
		parityUi: editorUi.parityUi,
		readOnlyRec: editorUi.readOnlyRec,
		externalContent,
		compatToasts: editorUi.compatToasts,
		chromeUi: editorUi.chromeUi,
		optionsState: editorUi.optionsState,
		findReplace: editorUi.findReplace,
		collab: collabCluster.collab,
		dialogs: collabCluster.dialogs,
		get shellState() {
			return collabCluster.shellState;
		},
		autosaveCtl: collabCluster.autosaveCtl,
		autosaveRecovery: collabCluster.autosaveRecovery,
		presentation: presentationCluster.presentation,
		presenterSession: presenter.presenterSession,
		exportWiring: exportNotes.exportWiring,
		exportUi: exportNotes.exportUi,
		ai,
		t: options.t,
		editingApi,
		exportingApi,
		deck,
		get editable() {
			return editable && isEditingAllowed(getCustomization());
		},
		set editable(next: boolean) {
			editable = next;
		},
		/** Whether the Protected View banner should show (see `enableEditing`). */
		get protectedViewActive() {
			return isProtectedViewActive();
		},
		/** Lift Protected View's read-only lock for the current document (File > Options > Trust Center). */
		enableEditing,
		get scale() {
			return derived.scale;
		},
		get effectivePercent() {
			return derived.effectivePercent;
		},
		get displaySlides() {
			return derived.displaySlides;
		},
		get packageDisplaySlides() {
			return derived.packageDisplaySlides;
		},
		get activeSlide() {
			return derived.activeSlide;
		},
		get chromeVisible() {
			return derived.chromeVisible;
		},
		get editingActive() {
			return derived.editingActive;
		},
		get showRibbon() {
			return derived.showRibbon;
		},
		get viewerMode() {
			return derived.viewerMode;
		},
		get autosaveActive() {
			return collabCluster.autosaveActive;
		},
		get autosaveEnabled() {
			return live.view ? collabCluster.autosavePreference : collabCluster.autosaveEnabled;
		},
		get autosaveToggleAvailable() {
			return collabCluster.autosaveToggleAvailable;
		},
		get autosaveDisabledReason() {
			return collabCluster.autosaveDisabledReason;
		},
		setAutosaveEnabled,
		liveController: live.controller,
		/** The live changes of the open file as the title bar shows them. */
		get liveView() {
			return live.view;
		},
		setLiveEnabled(enabled: boolean): void {
			if (live.controller.isLive() && enabled !== collabCluster.autosavePreference) {
				setAutosaveEnabled(enabled);
			}
		},
		get presenterMode() {
			return presenter.presenterMode;
		},
		set presenterMode(next: boolean) {
			presenter.presenterMode = next;
		},
		get stageContextMenu() {
			return editorUi.stageContextMenu;
		},
		set stageContextMenu(next) {
			editorUi.stageContextMenu = next;
		},
		get stageCanvasContextMenu() {
			return editorUi.stageCanvasContextMenu;
		},
		set stageCanvasContextMenu(next) {
			editorUi.stageCanvasContextMenu = next;
		},
		get activeMobileSheet() {
			return exportNotes.activeMobileSheet;
		},
		setActiveMobileSheet: exportNotes.setActiveMobileSheet,
		get notesExpanded() {
			return exportNotes.notesExpanded;
		},
		get versionHistoryOpen() {
			return collabCluster.versionHistoryOpen;
		},
		set versionHistoryOpen(next: boolean) {
			collabCluster.versionHistoryOpen = next;
		},
		get signatureWarningOpen() {
			return collabCluster.signatureWarningOpen;
		},
		enterPresenterView: presenter.enterPresenterView,
		endPresenterShow: presenter.endPresenterShow,
		togglePresenterAudience: presenter.togglePresenterAudience,
		closeSignatureWarning: collabCluster.closeSignatureWarning,
		restoreVersion: (bytes: Uint8Array) =>
			void replacement.restoreVersion(bytes, () => loader.load(bytes)),
		openFile: createOpenFile(loader, replacement, () => options.onopenfile, cloudDocument.clear),
		openRecentFile: createOpenRecentFile(loader, replacement, getHostStorage, cloudDocument.clear),
		createPresentation: createNewPresentation({
			loader,
			replacement,
			getOverride: () => options.onnewfile,
			editor,
			viewer,
			autosave: collabCluster.autosaveCtl,
			isProtectedView: isProtectedViewActive,
			isShared: () => collabCluster.collab.active,
			notify: (toast) => editorUi.compatToasts.notify(toast),
			startNew: () =>
				cloudDocument.startNew(
					options.getHostDocumentName?.() ?? {
						fileName: options.getFileName?.(),
						filePath: options.getFilePath(),
					},
				),
			onOpened: (bytes) => {
				createdSource = bytes;
			},
		}),
		cloudDocument,
		saveProgress,
		runQuickAccessCommand: (id) =>
			runQuickAccessCommand(id, {
				deck,
				exportingApi,
				runPdf: () => exportNotes.exportUi.runPdf(),
				parityUi: editorUi.parityUi,
				customization: getCustomization(),
			}),
		fieldContext,
		onNotesToggle: exportNotes.onNotesToggle,
		onNotesCommit: exportNotes.onNotesCommit,
		onFullscreenToggle: presentationCluster.onFullscreenToggle,
		onFullscreenChange: () => {
			const wasFullscreen = viewer.isFullscreen;
			presentationCluster.onFullscreenChange();
			if (wasFullscreen && !viewer.isFullscreen) {
				presenter.onFullscreenExit();
			}
		},
		onKeydown: presentationCluster.onKeydown,
		onWheel: presentationCluster.onWheel,
		downloadPptx: editingApi.downloadPptx,
		downloadAs: editingApi.downloadAs,
		destroy,
	};
}
