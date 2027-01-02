import {
	pastedPictures,
	armEditorKeyboard,
	createSaveRevisionController,
	announceSlideObject,
	cycleSelectableElement,
	editSlideObjectText,
	deliverPresentationResult,
	presentationVbaRevision,
	isCleanAfterSave,
	isCopyBetweenWindowsAllowed,
	isDialogAvailable,
	createSmartArtLayoutSwitch,
	mapCustomizedEditorKey,
	mapInlineTextFormatKey,
	moveGuide,
	openSlideObject,
	parentSelection,
	removeGuide,
	savedPresentationFileName,
	savedPresentationRevision,
} from 'ooxml-ui/pptx';
import type {
	CollaborationHistoryTarget,
	PptxSaveAcknowledgement,
	PptxSaveSnapshot,
	FreeformToolKind,
	ProgressiveDeckController,
	ResolvedCustomization,
	ResolvedKeyboardCustomization,
} from 'ooxml-ui/pptx';
import type {
	PptxAppProperties,
	PptxCoreProperties,
	PptxCustomProperty,
	PptxCustomShow,
	PptxElement,
	PptxHandler,
	PptxHeaderFooter,
	PptxLayoutPreview,
	PptxPresentationProperties,
	PptxSaveFormat,
	PptxSection,
	PptxSlide,
	TextSegment,
} from 'pptx-viewer-core';
import { buildThemeColorMap } from 'pptx-viewer-core';

import type { Translator } from '../i18n';
import type { DrawTool, Store, ViewerState } from '../state';
import type { ViewerChrome } from '../ui';
import { rasterizeMountedElement } from '../ui/context-menu-format-actions';
import { openHyperlinkEditDialog } from '../ui/hyperlink-edit-dialog';
import { openPasteSpecialDialog } from '../ui/paste-special-dialog';
import type { RegionSet } from '../ui/region-set';
import { syncAlignmentGuides } from './alignment-guide-view';
import { createChartFormatPaneHost } from './chart-format-pane-host';
import { createChartQuickActionsOverlay } from './chart-quick-actions-overlay';
import type { ChartQuickActionsOverlay } from './chart-quick-actions-overlay';
import { commitSlidePatch } from './commit-slide-patch';
import { createConnectorEndpointOverlay } from './connector-endpoint-overlay';
import type { ConnectorEndpointOverlay } from './connector-endpoint-overlay';
import { createCropModeController } from './crop-mode-controller';
import { createEditingChromeSync } from './editing-chrome-sync';
import {
	findActiveElement,
	findActiveElementsByIds,
	getActiveElements,
	mapActiveElement,
	replaceActiveElements,
} from './editor-active-elements';
import { enteredGroupBox, selectionOverlayBox } from './editor-controller-overlay';
import { createDrawModeController } from './editor-draw-mode';
import type { EditActions } from './editor-edit-ops';
import { createEditActions } from './editor-edit-ops';
import type { FindReplaceActions } from './editor-find-replace-actions';
import { createFindReplaceActions } from './editor-find-replace-actions';
import { attachCanvasImagePaste } from './editor-image-paste';
import { attachCanvasInlineProofing } from './editor-inline-proofing';
import { attachCanvasInlineRichPaste } from './editor-inline-rich-paste';
import { createEditorKeydownHandler } from './editor-keyboard';
import { selectionInteractivity } from './editor-lock-gates';
import { createEditorOps } from './editor-operations';
import type { EditorOps } from './editor-operations';
import { recordRecentColor } from './editor-recent-colors';
import { createStageInteractions } from './editor-stage-interactions';
import { createMotionPathController } from './motion-path-controller';
import { createOutlineAuthoringController } from './outline-authoring-controller';
import type { SelectionOverlay } from './selection-overlay';
import { createSelectionOverlay } from './selection-overlay';
import { selectedAdjustmentDescriptors } from './shape-adjust-gesture';

export interface EditorControllerDeps {
	doc: Document;
	store: Store<ViewerState>;
	getChrome(): ViewerChrome;
	getTranslator(): Translator;
	/** The viewer's dialog regions: the editor's dialogs close with the viewer. */
	getDialogRegions?(): RegionSet;
	getScale(): number;
	getLivePatcher?(): import('ooxml-ui/pptx').CollaborationLivePatcher | undefined;
	getHandler(): PptxHandler | null;
	/** Whether the deck is open in a shared session: its saves say so. */
	isSharedSession?: (() => boolean) | undefined;
	/** The rest of a deck that opened early, or `undefined` (`LoadingController`). */
	whenDeckLoaded?: () => Promise<void> | undefined;
	/** The deck on screen, when it opened early (`LoadingController`). */
	progressiveDeck?: () => ProgressiveDeckController | null;
	getRoomSlidesForSave?(): PptxSlide[] | undefined;
	/** Host `storage` option: Save / Save As go to `storage.save()` instead of a download. */
	getStorage?(): import('ooxml-ui/pptx').DocumentStorage | undefined;
	getSourceName?(): string | undefined;
	afterSave?(format: PptxSaveFormat): void;
	/** Where a save that met a newer version asks, and shows what was stored. */
	deck?: import('ooxml-ui/pptx').DeckReplacement;
	/** Shows what a delivered save lost. */
	onSaveNotice?: (toast: import('ooxml-ui/pptx').CompatibilityWarningToast) => void;
	/** The host acknowledged the current save revision: drop the crash-recovery copy. */
	discardRecoveryOnHostSave?(): void;
	/** Tells whether File > New started the open document and it has no file yet. */
	cloudDocument?: import('ooxml-ui/pptx').CloudDocumentController;
	/** Adopt a handler produced by an in-session mutation (Slide Master view CRUD). */
	setHandler(handler: PptxHandler, keepPrevious?: boolean): void;
	/** Options > General > "User name" override for new comment/reply authorship. */
	getUserName?: () => string | undefined;
	/** Learns which comments were written here. */
	commentRead?: import('ooxml-ui/pptx').CommentReadController | undefined;
	/** Host `listConversionScope` option: how far a bare caret's Bullets / Numbering reach. */
	getListConversionScope?: () => import('ooxml-ui/pptx').ListConversionScope | undefined;
	/** Options > Proofing > AutoCorrect, applied to committed inline-edit text. */
	transformCommittedText?: (text: string, previous?: string) => string;
	/** Host `onChange` callback: fired after every committed mutation. */
	onChange?: () => void;
	/** Host `onNotesUpdate` callback: the new text after a speaker-notes edit lands. */
	onNotesUpdate?: (notes: string) => void;
	/** Notified with slide-space coordinates on stage pointer move (collaboration cursor broadcast). */
	onCursorMove?: (x: number, y: number) => void;
	/**
	 * In-progress inline-editor text: the collaboration live preview and the
	 * autosave draft. `null` when the editor closes.
	 */
	onInlineTextInput?: (elementId: string | null, text: string) => void;
	/** Push any queued live-preview frame out before an inline commit lands. */
	flushInlineTextInput?: () => void;
	/** The host's keyboard customisation, read on every key press. */
	getKeyboardCustomization?: () => ResolvedKeyboardCustomization | undefined;
	/** The host's resolved UI customisation (Edit Points gating, hidden commands). */
	getCustomization?: () => ResolvedCustomization | undefined;
	/** File > Options > Proofing, for the checks while typing. */
	getProofingOptions?: () => import('ooxml-ui/pptx').ViewerProofingOptions | undefined;
	/**
	 * Offer a dialog to the host before the viewer opens its own: the building blocks
	 * (`createViewerBuildingBlocks`) turn these into host requests. Returns true when the host
	 * took it, so the viewer opens nothing. Unset for the full viewer.
	 */
	requestHostDialog?: (request: HostDialogRequest) => boolean;
}

/** A dialog the viewer would open, offered to the host first (see `requestHostDialog`). */
export type HostDialogRequest =
	| { kind: 'hyperlink' }
	| { kind: 'equation'; existingOmml: Record<string, unknown> | null }
	| { kind: 'find' }
	/** The keyboard shortcut help (`?`, Ctrl+/) toggled. */
	| { kind: 'shortcuts' };

export interface EditorController {
	hasActivePointerInteraction(): boolean;
	/** See {@link EditorOps.absorbArrival}. */
	absorbArrival: EditorOps['absorbArrival'];
	/** See {@link EditorOps.adoptVersion}. */
	adoptVersion: EditorOps['adoptVersion'];
	/** See {@link EditorOps.rewriteHistory}. */
	rewriteHistory: EditorOps['rewriteHistory'];
	/** The deck as File > Save writes it; the document stays as unsaved as it is. */
	serialize(): Promise<Uint8Array>;
	/** (Re)wire listeners + overlay into the current chrome (after mount). */
	attachChrome(): void;
	detachChrome(): void;
	/** Called by the render controller after every stage render. */
	onStageRendered(): void;
	/** True while editing owns the keyboard (selection or inline editing). */
	capturesKeyboard(): boolean;
	/** Drop history/selection/dirty state (new content loaded). */
	reset(): void;
	setEditable(editable: boolean): void;
	undo(): void;
	redo(): void;
	canUndo(): boolean;
	canRedo(): boolean;
	/** File > Options > Advanced > "Maximum number of undos". */
	setHistoryDepth(depth: number): void;
	/** The undo history; a collaboration session routes it through the room's own history. */
	readonly history: CollaborationHistoryTarget;
	deleteSelected(): void;
	duplicateSelected(): string | null;
	getSelectedElementId(): string | null;
	selectElements(ids: string[]): void;
	applyElementPatch(id: string, patch: Partial<PptxElement>): void;
	commitSlides(slides: PptxSlide[], currentSlide?: number): void;
	commitElementUpdates(slides: PptxSlide[], label?: string): void;
	/** Switch the Draw ribbon tab's active tool (also clears selection when leaving `'select'`). */
	setDrawTool(tool: DrawTool): void;
	/** Set the pen/highlighter stroke colour used by the next committed stroke. */
	setDrawColor(color: string, committed?: boolean): void;
	/** Set the pen/highlighter stroke width used by the next committed stroke. */
	setDrawWidth(width: number): void;
	/** Start Edit Points on `id` (context menu); false when it cannot be edited. */
	startEditPoints(id: string): boolean;
	/** Arm (or, with null, disarm) the Freeform: Shape / Curve drawing tool. */
	armFreeformTool(tool: FreeformToolKind | null): void;
	/** The formatting / insert / arrange actions for the editing chrome. */
	getEditActions(): EditActions;
	/** The Find & Replace actions for the ribbon's docked panel. */
	getFindReplaceActions(): FindReplaceActions;
	commitNotes(notes: string, notesSegments?: TextSegment[], slide?: number | string): void;
	commitNotesShapes(slideIndex: number, notesShapes: PptxElement[]): void;
	setHandoutSlidesPerPage(count: number): void;
	updateDocumentProperties(
		core: PptxCoreProperties,
		app: PptxAppProperties,
		custom: PptxCustomProperty[],
	): void;
	updatePresentationProperties(value: PptxPresentationProperties): void;
	/** Replace the whole section list as one undoable step (AI deck seam). */
	updateSections(value: PptxSection[]): void;
	updateHeaderFooter(value: PptxHeaderFooter): void;
	updateCustomShows(value: PptxCustomShow[]): void;
	save(format?: PptxSaveFormat): Promise<Uint8Array>;
	downloadAs(format: PptxSaveFormat, fileName?: string): Promise<void>;
	downloadPptx(fileName?: string): Promise<void>;
	/** The revision of the document as it is now (see `createSaveRevisionController`). */
	getSaveRevision(): number;
	/** Serialise for a host that persists the deck itself; the document stays dirty. */
	getSaveSnapshot(): Promise<PptxSaveSnapshot>;
	/** The host persisted `revision`: clean only if it is still current. */
	acknowledgeSave(revision: number): PptxSaveAcknowledgement;
	destroy(): void;
}

export function createEditorController(deps: EditorControllerDeps): EditorController {
	const { doc, store } = deps;
	let overlay: SelectionOverlay | null = null;
	let connectorEndpoints: ConnectorEndpointOverlay | null = null;
	let chartQuickActions: ChartQuickActionsOverlay | null = null;
	let attachedWrap: HTMLElement | null = null;
	let attachedRoot: HTMLElement | null = null;

	const updateToolbar = (): void => {
		const state = {
			editable: store.get().editable,
			canUndo: ops.canUndo(),
			canRedo: ops.canRedo(),
			undoLabel: ops.undoLabel(),
			redoLabel: ops.redoLabel(),
		};
		deps.getChrome().ribbon?.setEditState(state);
		deps.getChrome().titleBar?.setEditState(state);
		deps.getChrome().mobileToolbar?.setEditState(state);
	};

	const ops = createEditorOps({
		store,
		getHandler: deps.getHandler,
		setHandler: deps.setHandler,
		isSharedSession: deps.isSharedSession,
		whenDeckLoaded: deps.whenDeckLoaded,
		getRoomSlidesForSave: deps.getRoomSlidesForSave,
		onChange: deps.onChange,
		onNotesUpdate: deps.onNotesUpdate,
		onHistoryChange: () => updateToolbar(),
		transformCommittedText: deps.transformCommittedText,
		getPendingInlineTextEdit: () => interactions.readPendingInlineTextEdit?.(),
		readInlineList: () => interactions.readInlineList?.(),
		formatInlineList: (snapshot) => interactions.formatInlineList?.(snapshot) ?? false,
		cancelInlineList: () => interactions.closeInline(false),
	});

	// A room's history changes canUndo/canRedo without any local edit going through the ops.
	ops.history.subscribe(updateToolbar);

	const smartArtLayoutSwitch = createSmartArtLayoutSwitch({
		root: () => attachedRoot,
		translate: (key) => deps.getTranslator()(key),
		slide: () => {
			const state = store.get();
			const slide = state.slides[state.currentSlide];
			return state.editable && slide
				? { id: slide.id, elements: getActiveElements(state) }
				: undefined;
		},
		themeColorMap: () => {
			const { colorScheme } = store.get();
			return colorScheme && buildThemeColorMap(colorScheme);
		},
		endPreview: () => store.get().heldDeck?.end(),
		commit: (elementId, patch) => applyElementPatch(elementId, patch),
		history: ops.history,
	});
	const editActions = createEditActions({
		doc,
		progressiveDeck: deps.progressiveDeck,
		switchSmartArtLayout: smartArtLayoutSwitch.switchTo,
		getTranslator: deps.getTranslator,
		store,
		ops,
		getHandler: deps.getHandler,
		getPasteRoot: () => attachedRoot,
		isBetweenWindows: () => isCopyBetweenWindowsAllowed(deps.getCustomization?.()),
		setHandler: deps.setHandler,
		getUserName: deps.getUserName,
		commentRead: deps.commentRead,
		getListConversionScope: deps.getListConversionScope,
		enterInlineEdit: (id) => {
			interactions.closeInline(true);
			interactions.openInlineEdit(id);
		},
	});
	const findReplaceActions = createFindReplaceActions({
		store,
		ops,
		progressiveDeck: deps.progressiveDeck,
	});

	/** Shared by the `hyperlink` keyboard action and the public `applyElementPatch`. */
	const applyElementPatch = (id: string, patch: Partial<PptxElement>): void => {
		const state = store.get();
		// A group member (selected inside its group) is patched in place in its group.
		if (!state.editable || !findActiveElement(state, id)) {
			return;
		}
		ops.pushHistory();
		store.set(
			replaceActiveElements(
				state,
				mapActiveElement(state, id, (element) => ({ ...element, ...patch }) as PptxElement),
			),
		);
		ops.commitChange();
	};

	/** Ctrl+F / Ctrl+H: the host's find bar when it takes it, else the ribbon's panel. */
	const toggleFindReplace = (mode?: 'find' | 'replace'): void => {
		if (!deps.requestHostDialog?.({ kind: 'find' })) {
			deps.getChrome().ribbon?.toggleFindReplace(mode);
		}
	};

	/** Ctrl+K: open the hyperlink dialog for the currently selected element. */
	const openHyperlinkForSelection = (): void => {
		const customization = deps.getCustomization?.();
		if (customization && !isDialogAvailable(customization, 'hyperlink')) {
			return;
		}
		const state = store.get();
		const element = state.selectedElementId
			? findActiveElement(state, state.selectedElementId)
			: undefined;
		if (!element || deps.requestHostDialog?.({ kind: 'hyperlink' })) {
			return;
		}
		openHyperlinkEditDialog(
			doc,
			deps.getTranslator(),
			element,
			(patch) => applyElementPatch(element.id, patch),
			deps.getDialogRegions?.(),
		);
	};

	/** Ctrl+Shift+V, or paste-format fired from inside the inline editor. */
	const pasteFormatOntoSelection = (): void => {
		const state = store.get();
		if (state.formatPainterSourceId && state.selectedElementId) {
			ops.applyFormatPainter(state.formatPainterSourceId, state.selectedElementId);
		}
	};

	/**
	 * Live-format keyboard shortcuts fired from inside the inline text editor.
	 *
	 * The editor's own keydown listener stops propagation on every key (so
	 * ordinary viewer shortcuts never fire mid-edit), which means this handler,
	 * not `createEditorKeydownHandler`'s root switch, is the only place that
	 * ever sees these chords while text is under active edit. Bold/italic/
	 * underline are resolved separately from the shared keymap (they are
	 * deliberately not part of `mapEditorKey`); the rest reuse the exact same
	 * `mapEditorKey` decision the root handler makes elsewhere, with
	 * `isEditingText: true` forced since that is always true by construction
	 * here.
	 */
	const onInlineLiveFormatKey = (event: KeyboardEvent): boolean => {
		const boldItalicUnderline = mapInlineTextFormatKey(event);
		if (boldItalicUnderline === 'bold') {
			editActions.toggleBold();
			return true;
		}
		if (boldItalicUnderline === 'italic') {
			editActions.toggleItalic();
			return true;
		}
		if (boldItalicUnderline === 'underline') {
			editActions.toggleUnderline();
			return true;
		}
		const { action } = mapCustomizedEditorKey(
			event,
			{ isEditingText: true, canEdit: true, hasSelection: true },
			deps.getKeyboardCustomization?.(),
		);
		switch (action) {
			case 'alignLeft':
				editActions.setTextAlign('left');
				return true;
			case 'alignCenter':
				editActions.setTextAlign('center');
				return true;
			case 'alignRight':
				editActions.setTextAlign('right');
				return true;
			case 'alignJustify':
				editActions.setTextAlign('justify');
				return true;
			case 'increaseFontSize':
				editActions.stepFontSize('increase');
				return true;
			case 'decreaseFontSize':
				editActions.stepFontSize('decrease');
				return true;
			case 'copyFormat':
				editActions.toggleFormatPainter();
				return true;
			case 'pasteFormat':
				pasteFormatOntoSelection();
				return true;
			case 'hyperlink':
				openHyperlinkForSelection();
				return true;
			case 'clearFormatting':
				editActions.clearFormatting();
				return true;
			case 'find':
				toggleFindReplace('find');
				return true;
			case 'findReplace':
				toggleFindReplace('replace');
				return true;
			default:
				return false;
		}
	};

	/**
	 * Layout artwork for the New Slide / Layout gallery thumbnails.
	 *
	 * Fetched once a deck is present rather than during load, because parsing
	 * every layout part (and decoding the pictures it references) is only worth
	 * doing for a user who opens one of those menus. Core memoises the parse, so
	 * the second sync after it resolves is free.
	 */
	let layoutPreviews: ReadonlyMap<string, PptxLayoutPreview> = new Map();
	let layoutPreviewsPending = false;
	function ensureLayoutPreviews(): ReadonlyMap<string, PptxLayoutPreview> {
		const handler = deps.getHandler();
		if (handler && !layoutPreviewsPending && layoutPreviews.size === 0) {
			layoutPreviewsPending = true;
			void handler
				.getLayoutPreviews()
				.then((previews) => {
					layoutPreviews = new Map(previews.map((preview) => [preview.path, preview]));
					syncEditingChrome();
					return undefined;
				})
				// A layout that will not parse costs the user a name-only tile,
				// not a broken menu.
				.catch(() => undefined)
				.finally(() => {
					layoutPreviewsPending = false;
				});
		}
		return layoutPreviews;
	}

	const syncEditingChrome = createEditingChromeSync({
		store,
		getChrome: deps.getChrome,
		selectedElement: (state) => ops.selectedElement(state),
		layoutPreviews: ensureLayoutPreviews,
		getHandler: deps.getHandler,
		updatePictureSlides: (update) => {
			if (!store.get().editable) {
				return;
			}
			commitSlidePatch({ store, ops }, { slides: update(store.get().slides) });
		},
		getHeldDeckStyle: () => editActions.heldDeckStyleState(),
	});

	const interactions = createStageInteractions({
		doc,
		store,
		ops,
		getScale: deps.getScale,
		getOverlay: () => overlay,
		getLivePatcher: deps.getLivePatcher,
		getStageRoot: () => attachedWrap?.querySelector('.pptxv-stage') ?? null,
		onCursorMove: deps.onCursorMove,
		onInlineTextInput: deps.onInlineTextInput,
		flushInlineTextInput: deps.flushInlineTextInput,
		openObject: (id) => {
			const find = (elementId: string) => findActiveElement(store.get(), elementId);
			return openSlideObject(attachedWrap, find(id), {
				find,
				update: (elementId, patch) => {
					ops.pushHistory();
					ops.previewElement(elementId, patch);
					ops.commitChange();
				},
				translate: deps.getTranslator(),
			});
		},
		onEditEquation: (id, omml) => {
			if (!deps.requestHostDialog?.({ kind: 'equation', existingOmml: omml ?? null })) {
				deps.getChrome().ribbon?.openEquationEditor(id, omml);
			}
		},
		onEyedropper: (color) => editActions.setShapeFill(color),
		onInlineLiveFormatKey,
	});

	// Draw mode owns stage gestures while a pen, highlighter, or eraser is active.
	const drawMode = createDrawModeController({
		doc,
		store,
		editActions,
		interactions,
		getScale: deps.getScale,
		getStageOrigin() {
			const rect = overlay?.root.getBoundingClientRect();
			return { left: rect?.left ?? 0, top: rect?.top ?? 0 };
		},
		getStageRoot: () => attachedWrap?.querySelector('.pptxv-stage') ?? null,
	});

	// The on-canvas motion-path layer; it lives inside the stage transform, so it
	// owns its own re-mount lifecycle (see `motion-path-controller.ts`).
	const motionPath = createMotionPathController({
		doc,
		store,
		getTranslator: deps.getTranslator,
		getScale: deps.getScale,
		getStageWrap: () => attachedWrap,
		getSelectedElement: (state) => ops.selectedElement(state),
		onChangePath: (path) => editActions.setMotionPathData(path),
	});

	// Edit Points and the Freeform: Shape / Curve tools, also inside the stage.
	const outlineAuthoring = createOutlineAuthoringController({
		doc,
		store,
		getTranslator: deps.getTranslator,
		getScale: deps.getScale,
		getStageWrap: () => attachedWrap,
		getCustomization: deps.getCustomization,
		applyElementPatch: (id, patch) => applyElementPatch(id, patch),
		insertElement: (element) => editActions.insertElement(element),
	});

	// Picture crop mode's on-canvas overlay; like the motion path it lives
	// inside the stage transform and re-mounts after every stage rebuild.
	const cropMode = createCropModeController({
		doc,
		store,
		getTranslator: deps.getTranslator,
		getScale: deps.getScale,
		getStageWrap: () => attachedWrap,
		actions: editActions,
	});

	// The shared chart Format task pane, docked in the editor body.
	const chartFormatPane = createChartFormatPaneHost({
		doc,
		store,
		getTranslator: deps.getTranslator,
		actions: editActions,
		selectedElement: (state) => ops.selectedElement(state),
	});

	const syncOverlay = (): void => {
		// The format toolbar + inspector track selection even before the overlay
		// layer is mounted, so refresh them regardless of the overlay guard.
		syncEditingChrome();
		chartFormatPane.sync();
		motionPath.sync();
		outlineAuthoring.sync();
		cropMode.sync();
		if (!overlay) {
			return;
		}
		const state = store.get();
		// Crop mode replaces the selection chrome with its own crop handles.
		const chromeShown = state.editable && !state.presenting && !state.cropSession;
		const selected = chromeShown
			? // A group member selected inside its group resolves in slide space.
				findActiveElementsByIds(state, state.selectedElementIds).filter(
					// A shape in Edit Points mode shows its vertices, not its box.
					(element) => !outlineAuthoring.isEditingPoints(element.id),
				)
			: [];
		overlay.setBox(selectionOverlayBox(selected), deps.getScale());
		overlay.setGroupFrame(
			chromeShown ? enteredGroupBox(getActiveElements(state), state.selectedElementIds) : null,
			deps.getScale(),
		);
		// The chrome must only offer what the selection's `a:spLocks` allow: a
		// `noResize` shape shows no resize handles, a `noRotation` one no knob.
		const allowed = selectionInteractivity(state);
		overlay.setHandleVisibility({ resizable: allowed.resizable, rotatable: allowed.rotatable });
		overlay.setAdjustHandles(
			state.cropSession ? [] : selectedAdjustmentDescriptors(state),
			deps.getScale(),
		);
		connectorEndpoints?.sync();
		chartQuickActions?.sync();
		// View > Guides hides the overlay, never the model: `state.guides` stays
		// whole so snapping and saving still see every guide.
		syncAlignmentGuides(
			doc,
			overlay.root,
			state.showGuides ? state.guides : [],
			deps.getScale(),
			// Draggable + double-click-removable only while editing gestures apply
			// at all; a read-only or presenting viewer shows static lines, same as
			// every other on-canvas interaction.
			state.editable && !state.presenting
				? {
						onMoveGuide: (id, position) => {
							const current = store.get();
							store.set({ guides: moveGuide(current.guides, id, position, current.canvasSize) });
						},
						onRemoveGuide: (id) => {
							store.set({ guides: removeGuide(store.get().guides, id) });
						},
					}
				: undefined,
		);
	};

	const onKeyDown = createEditorKeydownHandler({
		getKeyboardCustomization: deps.getKeyboardCustomization,
		isActive: () => {
			const state = store.get();
			return state.editable && !state.presenting && !interactions.inlineActive();
		},
		getSelectedId: () => store.get().selectedElementId,
		deselect: () => ops.select(null),
		// A member selected inside a group steps back out to its group first.
		selectParent: () => {
			const state = store.get();
			const parent = state.selectedElementId
				? parentSelection(getActiveElements(state), state.selectedElementId)
				: null;
			if (parent) {
				ops.select(parent);
			}
			return parent !== null;
		},
		deleteSelected: () => ops.deleteSelected(),
		duplicateSelected: () => void ops.duplicateSelected(),
		copySelected: () => editActions.copy(),
		cutSelected: () => editActions.cut(),
		paste: () => editActions.paste(),
		canPaste: () => {
			const state = store.get();
			return Boolean(state.clipboardPayload && state.slides[state.currentSlide]);
		},
		selectAll: () => editActions.selectAll(),
		groupSelected: () => editActions.groupSelected(),
		ungroupSelected: () => editActions.ungroupSelected(),
		nudgeSelected: (dx, dy) => ops.nudgeSelected(dx, dy),
		undo: () => ops.undo(),
		redo: () => ops.redo(),
		cancelFormatPainter: () => {
			if (!store.get().formatPainterSourceId) {
				return false;
			}
			store.set({ formatPainterSourceId: null });
			return true;
		},
		toggleShortcuts: () => {
			if (!deps.requestHostDialog?.({ kind: 'shortcuts' })) {
				deps.getChrome().shortcuts.toggle();
			}
		},
		// Same action as Home > Editing > Find. Null when the host disabled the
		// ribbon, in which case there is no find panel to open and the chord
		// correctly does nothing.
		toggleFind: () => toggleFindReplace('find'),
		closeShortcuts: () => {
			const panel = deps.getChrome().shortcuts;
			if (!panel.isOpen()) {
				return false;
			}
			panel.close();
			return true;
		},
		setTextAlign: (align) => editActions.setTextAlign(align),
		stepFontSize: (direction) => editActions.stepFontSize(direction),
		copyFormat: () => editActions.toggleFormatPainter(),
		pasteFormat: pasteFormatOntoSelection,
		addSlide: () => editActions.addSlide(),
		openHyperlink: openHyperlinkForSelection,
		toggleFindReplace: () => toggleFindReplace('replace'),
		clearFormatting: () => editActions.clearFormatting(),
		cycleSelection: (direction) => {
			const state = store.get();
			const ids = getActiveElements(state).map((element) => element.id);
			const nextId = cycleSelectableElement(ids, state.selectedElementId, direction);
			if (nextId) {
				ops.select(nextId, [nextId]);
				announceSlideObject(doc, nextId);
			}
		},
		editText: () => editSlideObjectText(doc, store.get().selectedElementId),
		onPasteSpecial: () => {
			const customization = deps.getCustomization?.();
			if (
				!store.get().clipboardPayload ||
				(customization && !isDialogAvailable(customization, 'pasteSpecial'))
			) {
				return;
			}
			openPasteSpecialDialog(doc, deps.getTranslator(), {
				onConfirm: (format) => {
					editActions.pasteWithFormat(format, (pasted) => {
						if (format !== 'picture') {
							return;
						}
						requestAnimationFrame(() => {
							void pastedPictures(pasted, (id) => rasterizeMountedElement(doc, id)).then(
								(pictures) => editActions.replaceElements(pictures),
							);
						});
					});
				},
				regions: deps.getDialogRegions?.(),
			});
		},
	});

	/**
	 * Stage pointerdown: keep the keymap armed, then run the gesture.
	 *
	 * The gesture handlers call `preventDefault()`, which suppresses the focus
	 * move the click would otherwise make. Without this the keydown listener on
	 * the viewer root never fires again after a canvas click: focus sits on
	 * `document.body` and pressing Delete on a selected shape does nothing.
	 */
	const onStagePointerDown = (event: PointerEvent): void => {
		armEditorKeyboard(attachedRoot);
		drawMode.onStagePointerDown(event);
	};

	let detachImagePaste: (() => void) | undefined;
	let detachRichPaste: (() => void) | undefined;
	let detachProofing: (() => void) | undefined;
	const detachChrome = (): void => {
		detachImagePaste?.();
		detachImagePaste = undefined;
		detachRichPaste?.();
		detachRichPaste = undefined;
		detachProofing?.();
		detachProofing = undefined;
		interactions.closeInline(true);
		interactions.closeInline(false);
		attachedWrap?.removeEventListener('pointerdown', onStagePointerDown);
		attachedWrap?.removeEventListener('pointermove', interactions.onStagePointerMove);
		attachedWrap?.removeEventListener('dblclick', drawMode.onStageDblClick);
		attachedRoot?.removeEventListener('keydown', onKeyDown);
		attachedRoot?.removeEventListener('pointerdown', interactions.notePress, true);
		attachedWrap = null;
		attachedRoot = null;
		overlay?.destroy();
		overlay = null;
		connectorEndpoints?.dispose();
		connectorEndpoints = null;
		chartQuickActions?.dispose();
		chartQuickActions = null;
		motionPath.detach();
		outlineAuthoring.detach();
		cropMode.detach();
		chartFormatPane.detach();
	};

	// -- Store subscription: keep selection/overlay/toolbar consistent -------------

	const unsubscribe = store.subscribe((state, previous) => {
		smartArtLayoutSwitch.refresh();
		if (state.masterViewTarget !== previous.masterViewTarget) {
			ops.history.setMasterView(state.masterViewTarget !== null);
		}
		if (previous.editable && !state.editable) {
			interactions.retainAcceptedInlineText?.();
		}
		interactions.readInlineList?.();
		if (state.loading && !previous.loading) {
			interactions.closeInline(false);
		}
		if (state.currentSlide !== previous.currentSlide) {
			interactions.closeInline(true);
			if (state.selectedElementId) {
				ops.select(null);
				return; // re-notifies; overlay synced on the follow-up pass
			}
		}
		if (
			(state.slides !== previous.slides ||
				state.templateElementsBySlideId !== previous.templateElementsBySlideId ||
				state.slideMasters !== previous.slideMasters ||
				state.notesMaster !== previous.notesMaster ||
				state.handoutMaster !== previous.handoutMaster) &&
			state.selectedElementId &&
			!ops.selectedElement(state)
		) {
			ops.select(null);
			return;
		}
		if (state.editable !== previous.editable) {
			if (!state.editable) {
				interactions.closeInline(true);
				if (state.selectedElementId) {
					ops.select(null);
				}
			}
			updateToolbar();
		}
		if (state.drawTool !== previous.drawTool || state.editable !== previous.editable) {
			drawMode.syncCursor(attachedWrap);
		}
		syncOverlay();
	});

	// Serialise without clearing the dirty flag, deliver, and only then decide: a rejected upload
	// keeps the document unsaved, and so does an edit made while it was in flight.
	const saveChangeSources = (): readonly unknown[] => {
		const state = store.get();
		return [
			state.slides,
			state.templateElementsBySlideId,
			state.slideMasters,
			state.sections,
			presentationVbaRevision(deps.getHandler()),
		];
	};
	const saveRevision = createSaveRevisionController({
		getSources: saveChangeSources,
		serialize: () => ops.serialize(),
		ready: () => deps.whenDeckLoaded?.(),
		markClean: () => store.set({ dirty: false }),
		discardRecovery: () => deps.discardRecoveryOnHostSave?.(),
		cloudDocument: deps.cloudDocument,
	});
	const deliverSave = async (
		format: PptxSaveFormat,
		requestedName: string | undefined,
		reason: 'save' | 'saveAs',
	): Promise<void> => {
		// Slides that arrive while the save waits are no later edit.
		const waiting = deps.whenDeckLoaded?.();
		if (waiting) {
			await waiting;
		}
		const deck = deps.deck?.saveStarted();
		const revision = savedPresentationRevision(saveChangeSources());
		const storage = deps.getStorage?.();
		const sourceName = deps.getSourceName?.();
		// Without a name it is the open document's.
		const fileName = savedPresentationFileName(requestedName || sourceName, format);
		const bytes = await ops.serialize(reason === 'save' ? undefined : format);
		const isEdited = () => !isCleanAfterSave(revision, saveChangeSources());
		const saved = () => {
			store.set({ dirty: false });
			deps.afterSave?.(format);
		};
		await deliverPresentationResult({
			storage,
			sourceName,
			bytes,
			format,
			fileName,
			reason,
			notify: deps.onSaveNotice,
			open: { deck, isEdited, saved },
		});
	};

	return {
		attachChrome() {
			detachChrome();
			const chrome = deps.getChrome();
			overlay = createSelectionOverlay(doc, deps.getTranslator(), {
				onHandlePointerDown(handle, event) {
					interactions.beginHandleGesture('resize', event, handle);
				},
				onRotatePointerDown(event) {
					interactions.beginHandleGesture('rotate', event);
				},
				onAdjustPointerDown(event, descriptor) {
					interactions.beginAdjustGesture(event, descriptor);
				},
			});
			connectorEndpoints = createConnectorEndpointOverlay({
				doc,
				store,
				ops,
				getScale: deps.getScale,
				label: (kind) =>
					deps.getTranslator()(
						kind === 'start'
							? 'pptx.canvas.connectorEndpointStart'
							: 'pptx.canvas.connectorEndpointEnd',
					),
			});
			chartQuickActions = createChartQuickActionsOverlay({
				doc,
				t: deps.getTranslator(),
				store,
				ops,
				getScale: deps.getScale,
			});
			motionPath.attach();
			attachedWrap = chrome.stageWrap;
			attachedRoot = chrome.root;
			cropMode.attach(attachedRoot);
			chartFormatPane.attach(attachedRoot);
			// Before image paste, whose own listener moves the focus and so ends an edit.
			attachedRoot.addEventListener('pointerdown', interactions.notePress, true);
			detachImagePaste = attachCanvasImagePaste(attachedRoot, attachedWrap, {
				store,
				getHandler: deps.getHandler,
				isEditing: interactions.inlineActive,
				insertElement: editActions.insertElement,
				elementPaste: editActions.elementPaste,
			});
			detachRichPaste = attachCanvasInlineRichPaste(attachedRoot, {
				store,
				inlineElementId: () => interactions.inlineElementId(),
				closeInline: (commit) => interactions.closeInline(commit),
				openInlineEdit: (id) => interactions.openInlineEdit(id),
				pushHistory: () => ops.pushHistory(),
				previewElement: (id, patch) => ops.previewElement(id, patch),
				commitChange: () => ops.commitChange(),
			});
			detachProofing = attachCanvasInlineProofing(attachedRoot, {
				store,
				inlineElementId: () => interactions.inlineElementId(),
				getHandler: deps.getHandler,
				getCustomization: deps.getCustomization,
				getProofingOptions: deps.getProofingOptions,
				getTranslator: deps.getTranslator,
			});
			attachedWrap.addEventListener('pointerdown', onStagePointerDown);
			attachedWrap.addEventListener('pointermove', interactions.onStagePointerMove);
			attachedWrap.addEventListener('dblclick', drawMode.onStageDblClick);
			attachedRoot.addEventListener('keydown', onKeyDown);
			overlay.mount(attachedWrap);
			connectorEndpoints.mount(attachedWrap);
			chartQuickActions.mount(attachedWrap);
			updateToolbar();
			drawMode.syncCursor(attachedWrap);
			syncOverlay();
		},
		detachChrome,
		onStageRendered() {
			if (overlay && attachedWrap) {
				overlay.mount(attachedWrap);
				connectorEndpoints?.mount(attachedWrap);
				chartQuickActions?.mount(attachedWrap);
				syncOverlay();
			}
		},
		absorbArrival: (rewrite, assets, parts) => ops.absorbArrival(rewrite, assets, parts),
		adoptVersion: (version) => ops.adoptVersion(version),
		rewriteHistory: (map) => ops.rewriteHistory(map),
		serialize: () => ops.serialize(),
		hasActivePointerInteraction: () =>
			interactions.hasActivePointerInteraction() ||
			drawMode.isActive() ||
			cropMode.isDragging() ||
			Boolean(connectorEndpoints?.isActive()),
		capturesKeyboard() {
			const state = store.get();
			return state.editable && (state.selectedElementId !== null || interactions.inlineActive());
		},
		reset() {
			interactions.closeInline(false);
			drawMode.dispose();
			ops.clearHistory();
			store.set({
				selectedElementId: null,
				selectedElementIds: [],
				dirty: false,
				interactionActive: false,
				drawTool: 'select',
				editPointsElementId: null,
				freeformTool: null,
				formatPainterSourceId: null,
				cropSession: null,
				editTemplateMode: false,
				masterViewTarget: null,
				masterViewTab: 'slides',
			});
			updateToolbar();
		},
		setEditable(editable) {
			store.set({
				editable,
				...(!editable
					? { editTemplateMode: false, selectedElementId: null, selectedElementIds: [] }
					: {}),
			});
		},
		undo: () => ops.undo(),
		redo: () => ops.redo(),
		canUndo: () => ops.canUndo(),
		canRedo: () => ops.canRedo(),
		setHistoryDepth: (depth) => ops.setHistoryDepth(depth),
		history: ops.history,
		deleteSelected: () => ops.deleteSelected(),
		duplicateSelected: () => ops.duplicateSelected(),
		getSelectedElementId: () => store.get().selectedElementId,
		selectElements: (ids) => ops.select(ids.at(-1) ?? null, ids),
		applyElementPatch,
		commitElementUpdates(slides, label) {
			commitSlidePatch({ store, ops }, { slides }, label);
		},
		commitSlides(slides, currentSlide = store.get().currentSlide) {
			if (!store.get().editable) {
				return;
			}
			commitSlidePatch(
				{ store, ops },
				{
					slides,
					currentSlide: Math.max(0, Math.min(currentSlide, slides.length - 1)),
					selectedElementId: null,
					selectedElementIds: [],
				},
			);
		},
		setDrawTool: (tool) => drawMode.setTool(tool),
		setDrawColor: (color, committed = true) => {
			if (committed) {
				recordRecentColor(store, color);
			}
			drawMode.setColor(color);
		},
		setDrawWidth: (width) => drawMode.setWidth(width),
		startEditPoints: (id) => outlineAuthoring.startEditPoints(id),
		armFreeformTool: (tool) => outlineAuthoring.armFreeformTool(tool),
		getEditActions: () => editActions,
		getFindReplaceActions: () => findReplaceActions,
		commitNotes: (notes, notesSegments, slide) => ops.commitNotes(notes, notesSegments, slide),
		commitNotesShapes: (index, notesShapes) => ops.commitNotesShapes(index, notesShapes),
		setHandoutSlidesPerPage: (count) => ops.setHandoutSlidesPerPage(count),
		updateDocumentProperties: (core, app, custom) =>
			ops.updateDocumentProperties(core, app, custom),
		updatePresentationProperties: (value) => ops.updatePresentationProperties(value),
		updateSections: (value) => ops.updateSections(value),
		updateHeaderFooter: (value) => ops.updateHeaderFooter(value),
		updateCustomShows: (value) => ops.updateCustomShows(value),
		save: (format) => ops.save(format),
		getSaveRevision: () => saveRevision.getRevision(),
		getSaveSnapshot: () => saveRevision.snapshot(),
		acknowledgeSave: (revision) => saveRevision.acknowledge(revision),
		// Every name below goes through the shared save-name decision, so a host
		// that passes the deck it opened (`report.ppt`) gets `report.pptx` back
		// rather than a `.ppt` whose bytes are an OpenXML package. With a host
		// `storage` the bytes go to `storage.save()` instead of a download.
		downloadAs: (format, fileName) => deliverSave(format, fileName, 'saveAs'),
		// File > Save: `.pptx`, reported to the host's storage as `save` (Save As is `downloadAs`).
		downloadPptx: (fileName) => deliverSave('pptx', fileName, 'save'),
		destroy() {
			unsubscribe();
			smartArtLayoutSwitch.cancel();
			cropMode.destroy();
			interactions.dispose();
			drawMode.dispose();
			detachChrome();
		},
	};
}
