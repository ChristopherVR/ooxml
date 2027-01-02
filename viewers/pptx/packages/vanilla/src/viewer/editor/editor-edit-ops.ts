import {
	appendElementOnSlide,
	canInteractWithElement,
	createGuide,
	cropResetPatch,
	DEFAULT_INSERT_CHART_KIND,
	elementSizePatch,
	imageResetPatch,
	type TextBoxBounds,
	insertTextBoxForEditing,
	isElementIdInteractive,
	replacementPicturePatch,
	shapeFillChange,
	formatEditPatch,
} from 'ooxml-ui/pptx';
import type {
	ElementGeometryPatch,
	Guide,
	InsertChartKind,
	InsertChartOptions,
	ShapePresetType,
} from 'ooxml-ui/pptx';
/* oxlint-disable eslint/one-var -- pervasive pre-existing pattern in this file
   (many independent short-lived `const`s per action); merging them isn't a
   style choice here. */
import type {
	PptxElement,
	PptxHandler,
	SmartArtLayout,
	SmartArtLayoutType,
} from 'pptx-viewer-core';
import { isImageLikeElement, MIN_ELEMENT_SIZE } from 'pptx-viewer-core';

import type { Translator } from '../i18n';
import type { Store, ViewerState } from '../state';
import { commitSlidePatch } from './commit-slide-patch';
import { getActiveElements } from './editor-active-elements';
import type { AnimationActions } from './editor-animation-actions';
import { createAnimationActions } from './editor-animation-actions';
import { createApplyToSelected } from './editor-apply-to-selected';
import type { FormatFanOutScope } from './editor-apply-to-selected';
import type { ArrangeActions } from './editor-arrange-actions';
import { createArrangeActions } from './editor-arrange-actions';
import type { SlideBackgroundActions } from './editor-background-actions';
import { createSlideBackgroundActions } from './editor-background-actions';
import type { ChartFormatActions } from './editor-chart-format-actions';
import { createChartFormatActions } from './editor-chart-format-actions';
import type { ClipboardActions } from './editor-clipboard-actions';
import { createClipboardActions } from './editor-clipboard-actions';
import type { CommentActions } from './editor-comment-actions';
import { createCommentActions } from './editor-comment-actions';
import type { CropActions } from './editor-crop-actions';
import { createCropActions } from './editor-crop-actions';
import type { DeckActions } from './editor-deck-actions';
import { createDeckActions } from './editor-deck-actions';
import { patchShapeStyle } from './editor-format-mutations';
import type { GalleryActions } from './editor-gallery-actions';
import { createGalleryActions } from './editor-gallery-actions';
import type { InkActions } from './editor-ink-actions';
import { createInkActions } from './editor-ink-actions';
import type { InsertKind } from './editor-insert';
import { buildInsertElement, pickImageElement } from './editor-insert';
import { pickMediaElement } from './editor-insert-media';
import {
	buildActionButtonInsertElement,
	buildChartInsertElement,
	buildEquationInsertElement,
	buildFieldInsertElement,
	buildSmartArtInsertElement,
	resolveFieldDisplayText,
} from './editor-insert-structured';
import type { InspectorActions } from './editor-inspector-actions';
import { createInspectorActions } from './editor-inspector-actions';
import type { LiveColorActions } from './editor-live-colors';
import { createLiveColorActions } from './editor-live-colors';
import type { MasterViewCrudActions } from './editor-master-view-crud-actions';
import { createMasterViewCrudActions } from './editor-master-view-crud-actions';
import type { MergeActions } from './editor-merge-actions';
import { createMergeActions } from './editor-merge-actions';
import type { EditorOps } from './editor-operations';
import { recordRecentColor } from './editor-recent-colors';
import type { SectionActions } from './editor-section-actions';
import { createSectionActions } from './editor-section-actions';
import type { SlideActions } from './editor-slide-actions';
import { createSlideActions } from './editor-slide-actions';
import type { TextActions } from './editor-text-actions';
import { createTextActions } from './editor-text-actions';
import type { TransitionActions } from './editor-transition-actions';
import { createTransitionActions } from './editor-transition-actions';
import { isDeckViewToggleOption, patchViewPropertiesForToggle } from './editor-view-preferences';

/** A geometry patch from the inspector (all fields optional). */
export type GeometryPatch = ElementGeometryPatch;

/**
 * The full set of formatting / insert / arrange / clipboard / slide actions
 * exposed to the editing chrome (ribbon, inspector). Composed from the
 * focused per-concern action files (`editor-text-actions.ts`,
 * `editor-arrange-actions.ts`, `editor-clipboard-actions.ts`,
 * `editor-slide-actions.ts`) plus the shape/geometry/insert actions owned
 * directly here. Every mutating action is history-integrated (push -> mutate
 * -> commit) via the shared {@link EditorOps}.
 */
export interface EditActions
	extends
		TextActions,
		ArrangeActions,
		ClipboardActions,
		SlideActions,
		SlideBackgroundActions,
		TransitionActions,
		AnimationActions,
		InspectorActions,
		LiveColorActions,
		InkActions,
		DeckActions,
		GalleryActions,
		MergeActions,
		CropActions,
		ChartFormatActions {
	/** Slide section CRUD and ordering actions. */
	sections: SectionActions;
	/** Slide Master view sidebar CRUD (Insert/Duplicate/Delete/Rename Layout/Master). */
	masterView: MasterViewCrudActions;
	// Slide-level review comments, shared by desktop and mobile chrome.
	comments: CommentActions;
	/** Inspector: the layout family of the selected diagram, as the ribbon's Layouts gallery. */
	setSmartArtLayout(layout: SmartArtLayoutType): void;
	toggleFormatPainter(): void;
	/**
	 * Every pick adds `color` to the recent colours except a drag tick through
	 * the native colour picker (`committed: false`), which only applies live:
	 * the picker records the colour it settles on through `pushRecentColor`.
	 */
	setShapeFill(
		color: string,
		ref?: import('pptx-viewer-core').PptxThemeColorRef,
		committed?: boolean,
	): void;
	/** Same `committed` contract as {@link setShapeFill}, for the outline colour. */
	setShapeStroke(
		color: string,
		ref?: import('pptx-viewer-core').PptxThemeColorRef,
		committed?: boolean,
	): void;
	setShapeStrokeWidth(width: number): void;
	setShapeStyle(patch: Partial<import('pptx-viewer-core').ShapeStyle>): void;
	setShapeType(shapeType: string): void;
	/** B6: fold a colour into the deck's "Recent colours" MRU list; see `InspectorHandlers.pushRecentColor`. */
	pushRecentColor(hex: string): void;
	/** Commit an inspector geometry edit (X/Y/W/H/rotation). */
	setGeometry(patch: GeometryPatch): void;
	/**
	 * Run a Format pane edit so the fields it changes on the primary element also
	 * reach the rest of the selection, in the same undo step.
	 */
	inFormatPane(run: () => void): void;
	insert(
		kind: InsertKind,
		shapeType?: ShapePresetType,
		tableSize?: { rows: number; columns: number },
		textBounds?: TextBoxBounds,
	): void;
	insertImage(): Promise<void>;
	insertMedia(): Promise<void>;
	/** Existing history-tracked insertion transaction for a prepared element. */
	insertElement(element: PptxElement): void;
	/** Insert a default chart for the given dropdown entry (defaults to Column). */
	/** `options` carries the Insert Chart dialog's title and grouping. */
	insertChart(chartKind?: InsertChartKind, options?: InsertChartOptions): void;
	insertSmartArt(layout: SmartArtLayout, defaultItems: string[]): void;
	insertEquation(omml: Record<string, unknown>): void;
	updateEquation(id: string, omml: Record<string, unknown>): void;
	insertActionButton(shapeType: string): void;
	insertField(fieldType: string, value?: string): void;
	duplicateSelected(): void;
	deleteSelected(): void;
	/** Select every interactive element on the active slide (Home > Select > Select All). */
	selectAll(): void;
	toggleViewOption(
		option: 'showGrid' | 'showRulers' | 'showGuides' | 'snapToGrid' | 'snapToShape',
	): void;
	/**
	 * Add an alignment guide. Centred by default (View > H/V Guide); `position`
	 * is supplied when the guide was dragged off a ruler strip, where the shared
	 * `rulerDragToGuidePosition` already resolved the drop point.
	 */
	addGuide(axis: Guide['axis'], position?: number): void;
	activateEyedropper(): void;
	toggleSpellCheck(): void;
	replaceSelectedImage(): Promise<void>;
	resetSelectedImage(): void;
	resetSelectedCrop(): void;
}

export interface EditActionsDeps {
	/** Give a SmartArt diagram a layout, once the layout library is here. */
	switchSmartArtLayout?: (elementId: string, layout: string) => void;
	/** The element whose paste events the slide listens to. */
	getPasteRoot?: () => HTMLElement | null;
	/** Whether copied elements also go to viewers in other windows, and come from there. */
	isBetweenWindows?: () => boolean;
	/** The deck on screen, when it opened early: Apply To All waits for it. */
	progressiveDeck?: (() => import('ooxml-ui/pptx').ProgressiveDeckController | null) | undefined;
	doc: Document;
	/** Live getter: a `setLocale` switch must reach the master-view CRUD actions. */
	getTranslator(): Translator;
	store: Store<ViewerState>;
	ops: EditorOps;
	enterInlineEdit?: (id: string) => void;
	/** Live handler getter (deck-level theme apply); null before a load. */
	getHandler(): PptxHandler | null;
	/** See `MasterViewCrudActionsDeps.setHandler`. */
	setHandler(handler: PptxHandler, keepPrevious?: boolean): void;
	/** Options > General > "User name" override for new comment/reply authorship. */
	getUserName?: () => string | undefined;
	/** Learns which comments were written here. */
	commentRead?: import('ooxml-ui/pptx').CommentReadController | undefined;
	/** Live host `listConversionScope` option, read on every Bullets / Numbering press. */
	getListConversionScope?: () => import('ooxml-ui/pptx').ListConversionScope | undefined;
}

/**
 * Build the {@link EditActions} bound to the viewer store + history ops.
 * Separated from {@link EditorOps} so `editor-operations.ts` stays focused on
 * the core selection/gesture/history primitives it already owns.
 */
export function createEditActions(deps: EditActionsDeps): EditActions {
	const { doc, store, ops } = deps;
	const fanOut: FormatFanOutScope = { active: false };
	const applyToSelected = createApplyToSelected(store, ops, fanOut);
	const deckActions = createDeckActions({ store, ops, getHandler: deps.getHandler });

	/** Append a freshly-built element to the current slide, selected. */
	const insertElement = (element: PptxElement | null): string | undefined => {
		if (!element) {
			return;
		}
		const state = store.get();
		if (!state.editable || !state.slides[state.currentSlide]) {
			return;
		}
		const landed = commitSlidePatch(deps, {
			slides: appendElementOnSlide(state.slides, state.currentSlide, element),
			selectedElementId: element.id,
			selectedElementIds: [element.id],
		});
		return landed ? element.id : undefined;
	};

	return {
		insertElement,
		inFormatPane(run) {
			const previous = fanOut.active;
			fanOut.active = true;
			try {
				run();
			} finally {
				fanOut.active = previous;
			}
		},
		...createTextActions(store, applyToSelected, deps.getListConversionScope),
		...createArrangeActions({ store, ops, applyToSelected }),
		...createClipboardActions({
			store,
			ops,
			getHandler: deps.getHandler,
			getPasteRoot: deps.getPasteRoot,
			isBetweenWindows: deps.isBetweenWindows,
		}),
		...createSlideActions({ store, ops, getHandler: deps.getHandler }),
		...createSlideBackgroundActions({ store, ops }),
		...createTransitionActions({
			store,
			ops,
			progressiveDeck: deps.progressiveDeck,
			applyToAllLabel: () => deps.getTranslator()('pptx.headerFooter.applyToAll'),
		}),
		...createAnimationActions({ store, ops }),
		...createInspectorActions(applyToSelected),
		setSmartArtLayout: (layout) => {
			const { selectedElementId } = store.get();
			if (selectedElementId) {
				deps.switchSmartArtLayout?.(selectedElementId, layout);
			}
		},
		...createLiveColorActions({ store, ops, applyToSelected }),
		...createInkActions({ store, ops }),
		...deckActions,
		...createGalleryActions({
			store,
			ops,
			getHandler: deps.getHandler,
			insertElement,
			switchSmartArtLayout: deps.switchSmartArtLayout,
		}),
		...createMergeActions({ store, ops }),
		...createCropActions({ doc, store, ops }),
		...createChartFormatActions({ store, applyToSelected }),
		sections: createSectionActions(store, ops),
		masterView: createMasterViewCrudActions({
			doc,
			getTranslator: deps.getTranslator,
			store,
			ops,
			getHandler: deps.getHandler,
			setHandler: deps.setHandler,
		}),
		comments: createCommentActions({
			store,
			ops,
			getUserName: deps.getUserName,
			read: deps.commentRead,
		}),
		toggleFormatPainter() {
			const state = store.get();
			store.set({
				formatPainterSourceId: state.formatPainterSourceId ? null : state.selectedElementId,
			});
		},

		// Picking a flat colour swatch implies solid fill, so it also clears any
		// active gradient/pattern mode (mirrors the React/Vue "Fill & Stroke" panel).
		// The patch itself comes from the shared `shapeFillChange`/`formatEditPatch`
		// decision functions so the two keys can't drift from the other bindings.
		setShapeFill: (color, ref, committed = true) => {
			if (committed) {
				recordRecentColor(store, color);
			}
			applyToSelected((el) => patchShapeStyle(el, shapeFillChange(color, ref)));
		},
		setShapeStroke: (color, ref, committed = true) => {
			if (committed) {
				recordRecentColor(store, color);
			}
			applyToSelected((el) => formatEditPatch(el, { stroke: { color, ref } }));
		},
		setShapeStrokeWidth: (width) =>
			applyToSelected((el) => patchShapeStyle(el, { strokeWidth: Math.max(0, width) })),
		setShapeStyle: (patch) => applyToSelected((el) => patchShapeStyle(el, patch)),
		setShapeType: (shapeType) =>
			applyToSelected((el) => (el.type === 'shape' ? { shapeType } : {})),
		pushRecentColor: (hex) => recordRecentColor(store, hex),

		setGeometry(patch) {
			applyToSelected((element) => {
				const next: Partial<PptxElement> = {};
				if (patch.x !== undefined && Number.isFinite(patch.x)) {
					next.x = Math.round(patch.x);
				}
				if (patch.y !== undefined && Number.isFinite(patch.y)) {
					next.y = Math.round(patch.y);
				}
				const side = (value: number | undefined) =>
					value !== undefined && Number.isFinite(value)
						? Math.max(MIN_ELEMENT_SIZE, Math.round(value))
						: undefined;
				// The members of a group and the rows of a table go along.
				Object.assign(
					next,
					elementSizePatch(element, { width: side(patch.width), height: side(patch.height) }),
				);
				if (patch.rotation !== undefined && Number.isFinite(patch.rotation)) {
					next.rotation = patch.rotation;
				}
				if (element.type === 'zoom' && element.zoomType === 'summary' && patch.summaryTargets) {
					return { ...next, summaryTargets: patch.summaryTargets };
				}
				if (element.type === 'zoom' && element.zoomType !== 'summary') {
					return {
						...next,
						...(patch.zoomImageType !== undefined
							? {
									zoomImageType: patch.zoomImageType,
									imagePath: patch.imagePath,
									imageData: patch.imageData,
								}
							: {}),
						...(patch.returnToParent !== undefined ? { returnToParent: patch.returnToParent } : {}),
						...(patch.zoomShowBackground !== undefined
							? { zoomShowBackground: patch.zoomShowBackground }
							: {}),
						...(patch.transitionDurationMs !== undefined
							? { transitionDurationMs: patch.transitionDurationMs }
							: {}),
					};
				}
				return next;
			});
		},

		insert(kind, shapeType, tableSize, textBounds) {
			const state = store.get();
			if (!state.slides[state.currentSlide]) {
				return;
			}
			const element = buildInsertElement(kind, state.canvasSize, shapeType, tableSize);
			if (element.type === 'text') {
				insertTextBoxForEditing(element, insertElement, deps.enterInlineEdit, textBounds);
			} else {
				insertElement(element);
			}
		},
		async insertImage() {
			const state = store.get();
			if (!state.editable || !state.slides[state.currentSlide]) {
				return;
			}
			insertElement(await pickImageElement(doc, state.canvasSize));
		},
		async insertMedia() {
			const state = store.get();
			if (!state.editable || !state.slides[state.currentSlide]) {
				return;
			}
			insertElement(await pickMediaElement(doc, state.canvasSize));
		},

		insertChart(chartKind = DEFAULT_INSERT_CHART_KIND, options) {
			const state = store.get();
			if (!state.slides[state.currentSlide]) {
				return;
			}
			insertElement(buildChartInsertElement(chartKind, state.canvasSize, options));
		},
		insertSmartArt(layout, defaultItems) {
			const state = store.get();
			if (!state.slides[state.currentSlide]) {
				return;
			}
			insertElement(buildSmartArtInsertElement(layout, defaultItems, state.canvasSize));
		},
		insertEquation(omml) {
			const state = store.get();
			if (!state.slides[state.currentSlide]) {
				return;
			}
			insertElement(buildEquationInsertElement(omml, state.canvasSize));
		},
		updateEquation: (id, omml) => ops.updateEquation(id, omml),
		insertActionButton(shapeType) {
			const state = store.get();
			if (!state.slides[state.currentSlide]) {
				return;
			}
			insertElement(buildActionButtonInsertElement(shapeType, state.canvasSize));
		},
		insertField(fieldType, value) {
			const state = store.get();
			if (!state.slides[state.currentSlide]) {
				return;
			}
			const displayText =
				value ?? resolveFieldDisplayText(fieldType, { slideNumber: state.currentSlide + 1 });
			insertElement(buildFieldInsertElement(fieldType, displayText, state.canvasSize));
		},

		duplicateSelected: () => void ops.duplicateSelected(),
		deleteSelected: () => ops.deleteSelected(),
		selectAll() {
			const state = store.get();
			// Template-owned elements are only selectable while edit-template mode
			// is on, so the same interactivity rule the pointer uses applies here.
			const ids = getActiveElements(state)
				.filter((element) => isElementIdInteractive(element.id, state.editTemplateMode))
				.map((element) => element.id);
			if (ids.length > 0) {
				ops.select(ids.at(-1) ?? null, ids);
			}
		},
		toggleViewOption(option) {
			const state = store.get();
			const nextValue = !state[option];
			// PowerPoint round-trips snap-to-grid, snap-to-shape (`snapToObjects`)
			// and show-guides through `ppt/viewProps.xml`'s `p:viewPr`; write the
			// flip back into `viewProperties` (outside history: view toggles are
			// not undoable) so a save persists it, mirroring the shared
			// `viewer-preferences` decision every binding uses to seed the same
			// three toggles on load.
			store.set(
				isDeckViewToggleOption(option)
					? {
							[option]: nextValue,
							viewProperties: patchViewPropertiesForToggle(state, option, nextValue),
						}
					: { [option]: nextValue },
			);
			for (const root of doc.querySelectorAll('.pptxv')) {
				root.classList.toggle(`pptxv-${option}`, nextValue);
			}
		},
		addGuide(axis, position) {
			const state = store.get();
			const guide = createGuide(`guide-${Date.now()}`, axis, state.canvasSize);
			store.set({
				guides: [...state.guides, position === undefined ? guide : { ...guide, position }],
			});
		},
		activateEyedropper: () => store.set({ eyedropperActive: true }),
		toggleSpellCheck: () => store.set({ spellCheckEnabled: !store.get().spellCheckEnabled }),
		async replaceSelectedImage() {
			const replacement = await pickImageElement(doc, store.get().canvasSize);
			if (replacement?.type !== 'image' || !replacement.imageData) {
				return;
			}
			const picture = ops.selectedElement(store.get());
			if (!picture || !isImageLikeElement(picture)) {
				return;
			}
			const patch = await replacementPicturePatch(picture, replacement.imageData);
			// The selection may have moved while the picture was read.
			applyToSelected((el) => (el.id === picture.id ? (patch as Partial<PptxElement>) : {}));
		},
		resetSelectedImage: () =>
			applyToSelected((el) => (isImageLikeElement(el) ? imageResetPatch() : {})),
		resetSelectedCrop: () =>
			applyToSelected((el) =>
				isImageLikeElement(el) && canInteractWithElement(el, 'crop') ? cropResetPatch() : {},
			),
	};
}
