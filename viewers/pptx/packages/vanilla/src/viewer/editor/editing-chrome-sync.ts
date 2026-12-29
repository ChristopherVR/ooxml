import {
	canCropElement,
	canInteractWithElement,
	canMergeShapes,
	bindTableViewOptions,
	createTableBorderPen,
	createTableViewOptions,
	galleryDeckView,
	mergeHostFontFamilies,
	formatSelectionElements,
} from 'ooxml-ui/pptx';
import type { DeckStyleState, PictureRibbonState, RibbonGalleryContext } from 'ooxml-ui/pptx';
/* oxlint-disable eslint/one-var -- pervasive pre-existing pattern in this file
   (many independent short-lived `const`s building each chrome update payload);
   merging them isn't a style choice here. */
import type { PptxElement, PptxHandler, PptxLayoutPreview } from 'pptx-viewer-core';
import { buildThemeColorMap } from 'pptx-viewer-core';

import type { Store, ViewerState } from '../state';
import type { ViewerChrome } from '../ui';
import { combineCommentMentionAuthors } from '../ui/comment-mention-typeahead';
import type { LayoutOption } from '../ui/ribbon/ribbon-types';
import { findActiveElement } from './editor-active-elements';
import { chartFormatTargetOf } from './editor-chart-format-actions';
import { currentRecentColors, recordRecentColor } from './editor-recent-colors';
import { selectedCells } from './editor-table-text-format';
import { buildInspectorState } from './inspector-state-builder';

/**
 * G10: whether `a:spLocks`/`a:grpSpLocks`'s `@noGrp` allows the current
 * selection to be grouped/ungrouped, mirroring the guard
 * `editor-arrange-mutations.ts`'s `groupSelection`/`ungroupSelection` already
 * enforce on the commands themselves.
 */
function resolveSelectionGroupable(state: ViewerState): boolean {
	return state.selectedElementIds.every((id) =>
		canInteractWithElement(findActiveElement(state, id) ?? null, 'group'),
	);
}

/** The selected elements in selection order (Merge Shapes keeps the first one's format). */
function selectedElements(state: ViewerState): PptxElement[] {
	// A group member (selected inside its group) resolves in slide space.
	return state.selectedElementIds
		.map((id) => findActiveElement(state, id))
		.filter((element): element is PptxElement => element !== undefined);
}

/**
 * Flatten every slide master's layouts into the `{ path, name }` options the
 * Home > Slides group's New Slide / Layout menus consume (React derives the
 * same list from the load pipeline's `layoutOptions`).
 */
export function collectLayoutOptions(state: ViewerState): LayoutOption[] {
	const options: LayoutOption[] = [];
	const seen = new Set<string>();
	for (const master of state.slideMasters) {
		for (const layout of master.layouts ?? []) {
			if (!layout.path || seen.has(layout.path)) {
				continue;
			}
			seen.add(layout.path);
			options.push({
				path: layout.path,
				name: layout.name || layout.path.split('/').pop() || layout.path,
			});
		}
	}
	return options;
}

/**
 * The shared ribbon galleries' context: the primary selection, the deck theme
 * and, once a deck is loaded, the handler's style-matrix resolver (so Shape
 * Styles previews resolve `<p:style>` exactly as the load path does).
 */
export function buildRibbonGalleryContext(
	state: ViewerState,
	element: PptxElement | undefined,
	handler: PptxHandler | null | undefined,
	held?: DeckStyleState | undefined,
	/** Viewer state the colour and pen galleries read: Recent Colors and the Draw Borders pen. */
	extras?: Pick<RibbonGalleryContext, 'recentColors' | 'rememberColor' | 'tablePen' | 'tableView'>,
): RibbonGalleryContext {
	// While a hover preview shows, galleries are built from the original deck (stable tiles).
	const deck = galleryDeckView(held, {
		theme: {
			name: state.themeName,
			colorScheme: state.colorScheme,
			fontScheme: state.fontScheme,
			formatScheme: state.formatScheme,
		},
		themeColorMap: state.colorScheme ? buildThemeColorMap(state.colorScheme) : undefined,
		activeSlide: state.slides[state.currentSlide] ?? null,
	});
	return {
		element: element ?? null,
		themeColorMap: deck.themeColorMap,
		theme: deck.theme,
		resolveStyleMatrix: handler
			? (xml, effectSchemeId) => handler.resolveStyleMatrixReferences(xml, effectSchemeId)
			: undefined,
		activeSlide: deck.activeSlide ?? null,
		...(handler?.getThemeVariants().length ? { themeVariants: handler.getThemeVariants() } : {}),
		selectedTableCells:
			state.selectedTableCells.length > 0
				? state.selectedTableCells
				: state.selectedTableCell
					? [state.selectedTableCell]
					: [],
		...extras,
	};
}

/**
 * Keep the editing chrome (ribbon + property inspector) in sync with the
 * selected element. Extracted from `editor-controller` to keep that file
 * within the size budget; pure aside from the imperative chrome `update`
 * calls.
 */
export interface EditingChromeSyncDeps {
	store: Store<ViewerState>;
	getChrome(): ViewerChrome;
	selectedElement(state: ViewerState): PptxElement | undefined;
	/**
	 * Layout artwork for the New Slide / Layout gallery thumbnails.
	 *
	 * A getter rather than part of `ViewerState`: the previews are derived from
	 * the archive, not editable document content, and they arrive after the
	 * first sync because parsing them is deferred until a deck is loaded.
	 */
	layoutPreviews?(): ReadonlyMap<string, PptxLayoutPreview>;
	/** The loaded deck's handler (ribbon gallery style-matrix resolution); null before a load. */
	getHandler?(): PptxHandler | null;
	updatePictureSlides?: PictureRibbonState['updateSlides'];
	/** The original deck while a Design gallery hover preview shows. */
	getHeldDeckStyle?(): DeckStyleState | undefined;
}

/** Build the `sync()` function that refreshes the ribbon + inspector. */
export function createEditingChromeSync(deps: EditingChromeSyncDeps): () => void {
	// The Table Design > Draw Borders pen: one per viewer, kept for its life.
	const tablePen = createTableBorderPen();
	// Table view preferences (View Gridlines): a viewer preference, mirrored onto the root only.
	const tableView = createTableViewOptions();
	let boundRoot: HTMLElement | undefined;
	const rememberColor = (hex: string) => recordRecentColor(deps.store, hex);
	return () => {
		const state = deps.store.get();
		const chrome = deps.getChrome();
		const { ribbon, inspector } = chrome;
		if (chrome.root !== boundRoot) {
			boundRoot = chrome.root;
			bindTableViewOptions(tableView, chrome.root);
		}
		const editingVisible = state.editable && !state.presenting;
		// The thumbnail rail's pinned Add Slide footer and slide menu are editing affordances.
		chrome.thumbnails?.setAddSlideVisible(editingVisible);
		chrome.thumbnails?.setMenuEnabled(editingVisible);
		if (!ribbon && !inspector) {
			return;
		}
		ribbon?.setEditable(editingVisible);
		ribbon?.setSpellCheck?.(state.spellCheckEnabled);
		// The panel toggle in the quick-access row hides the inspector without
		// leaving edit mode (React's `isInspectorPaneOpen`).
		inspector?.setEditable(editingVisible && state.inspectorOpen);
		ribbon?.setInspectorOpen(state.inspectorOpen);

		// A running show hides the ribbon and the inspector outright
		// (`.pptxv-presenting` in the stylesheet), so refreshing their contents
		// on every slide change is work nobody can see - and it is not small:
		// the selection refresh walks the layout gallery, the font/size/
		// transition menus and every inspector section. React has no equivalent
		// cost because it unmounts the editing chrome for the duration. Leaving
		// the show flips `presenting`, which runs this sync again in full.
		if (state.presenting) {
			return;
		}

		const el = editingVisible ? deps.selectedElement(state) : undefined;

		ribbon?.updateSelection(el, {
			hasClipboard: state.clipboardPayload !== null,
			slideCount: state.slides.length,
			selectedCount: state.selectedElementIds.length,
			selectionGroupable: resolveSelectionGroupable(state),
			formatPainterActive: state.formatPainterSourceId !== null,
			selectedElementId: state.selectedElementId ?? undefined,
			animationSlideId: state.slides[state.currentSlide]?.id,
			animationSlide: state.slides[state.currentSlide],
			animations: state.slides[state.currentSlide]?.animations ?? [],
			animationTimelineAnchors: state.slides[state.currentSlide]?.animationTimelineAnchors ?? [],
			layouts: collectLayoutOptions(state),
			layoutPreviews: deps.layoutPreviews?.(),
			currentLayoutPath: state.slides[state.currentSlide]?.layoutPath,
			themeFonts: {
				heading: state.fontScheme?.majorFont?.latin,
				body: state.fontScheme?.minorFont?.latin,
			},
			embeddedFontFamilies: state.embeddedFonts.map((font) => font.name),
			// The host's fonts (the `fonts` option) first, then those added in Options.
			customFontFamilies: mergeHostFontFamilies(state.hostFontFamilies, state.customFontFamilies),
			recentColors: currentRecentColors(state),
			themeColorMap: state.colorScheme ? buildThemeColorMap(state.colorScheme) : undefined,
			selectedCells: el?.type === 'table' ? selectedCells(state) : undefined,
			selection: el ? selectedElements(state) : [],
			canMergeShapes: editingVisible && canMergeShapes(selectedElements(state)),
			canCrop: state.selectedElementIds.length === 1 && canCropElement(el),
			cropActive: state.cropSession !== null,
			galleryContext: buildRibbonGalleryContext(
				state,
				el,
				deps.getHandler?.(),
				deps.getHeldDeckStyle?.(),
				{ recentColors: currentRecentColors(state), rememberColor, tablePen, tableView },
			),
			picture: {
				slideIndex: state.currentSlide,
				slides: state.slides,
				selectedIds: state.selectedElementIds,
				updateSlides: deps.updatePictureSlides,
				loadImage: (path) => deps.getHandler?.()?.getImageData(path) ?? Promise.resolve(undefined),
				loadPart: (path) =>
					deps.getHandler?.()?.getMediaArrayBuffer(path) ?? Promise.resolve(undefined),
			},
			chartFormatTarget: chartFormatTargetOf(state),
		});
		ribbon?.setDrawState({
			tool: state.drawTool,
			color: state.drawColor,
			width: state.drawWidth,
			recentColors: currentRecentColors(state),
			freeformTool: state.freeformTool,
		});

		const activeSlide = state.slides[state.currentSlide];
		inspector?.update({
			selection: formatSelectionElements(el, state.selectedElementIds, activeSlide?.elements),
			...buildInspectorState(
				el,
				state.selectedTableCell,
				state.selectedTableCells,
				state.selectedTextRange,
				state.mediaDataUrls,
				state.chartPartSelection,
				currentRecentColors(state),
				state.colorScheme ? buildThemeColorMap(state.colorScheme) : undefined,
			),
		});
		inspector?.updateDeck({
			slideCount: state.slides.length,
			currentSlide: state.currentSlide,
			canvasSize: state.canvasSize,
			slideSize: state.slideSize,
			firstSlideNumber: state.firstSlideNumber,
			// Design > Slide Size's rescale prompt only applies when the deck has
			// content to rescale; an empty deck adopts a new size directly.
			hasDeckElements: state.slides.some((slide) => slide.elements.length > 0),
			elements: activeSlide?.elements ?? [],
			selectedIds: state.selectedElementIds,
			selectedElementId: el?.id,
			...(el ? { selectedElement: el } : {}),
			comments: activeSlide?.comments ?? [],
			commentMentionAuthors: combineCommentMentionAuthors(
				state.modernCommentAuthors,
				state.commentAuthors,
			),
			customShows: state.customShows,
			docTitle: state.coreProperties?.title,
			docAuthor: state.coreProperties?.creator,
			editable: editingVisible,
			presentationProperties: state.presentationProperties,
			themeOptions: state.themeOptions,
			activeSlide,
			editTemplateMode: state.editTemplateMode,
			slideMasters: state.slideMasters,
			colorScheme: state.colorScheme,
			fontScheme: state.fontScheme,
			themeName: state.themeName,
			tagCollections: state.tagCollections,
			notesCanvasSize: state.notesCanvasSize,
			notesPlaceholderCount: state.notesMaster
				? (state.notesMaster.placeholders?.length ?? 0)
				: undefined,
			handoutPlaceholderCount: state.handoutMaster
				? (state.handoutMaster.placeholders?.length ?? 0)
				: undefined,
		});
	};
}
