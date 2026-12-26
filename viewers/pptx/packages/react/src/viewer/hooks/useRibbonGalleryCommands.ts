import {
	bindTableViewOptions,
	commitsThroughDeckStyle,
	createTableBorderPen,
	createTableViewOptions,
	galleryDeckView,
	planGalleryFanOut,
	tableLayoutCells,
} from 'ooxml-ui/pptx';
import type {
	DeckStyleHost,
	RibbonGalleryApplyResult,
	RibbonGalleryCommandId,
	RibbonGalleryContext,
} from 'ooxml-ui/pptx';
/**
 * useRibbonGalleryCommands: builds the {@link RibbonGalleryCommands} value
 * the viewer provides to every ribbon gallery.
 *
 * All decisions (what a gallery offers, what a pick writes) are shared; this
 * hook only gathers the context from viewer state and maps the apply result
 * kinds onto the viewer's paths: element patches go through `updateElementById`
 * (which records history via `markDirty`); theme, colour and font scheme picks,
 * like the effect and background picks, through the Design galleries' shared
 * commit (`deckStyle`), and through the theme handlers only without one.
 */
import type {
	PptxElement,
	PptxHandler,
	PptxSlide,
	PptxTheme,
	PptxThemeColorScheme,
	PptxThemeFontScheme,
} from 'pptx-viewer-core';
import { useCallback, useEffect, useMemo, useState } from 'react';
import type { RefObject } from 'react';

import type { RibbonGalleryCommands } from '../components/ribbon-gallery-context';
import type { TableCellEditorState } from '../types';
import type { ElementOperations } from './element-operations-types';

export interface UseRibbonGalleryCommandsInput {
	selectedElement: PptxElement | null | undefined;
	theme: PptxTheme | undefined;
	themeColorMap: Readonly<Record<string, string>> | undefined;
	handlerRef: RefObject<PptxHandler | null>;
	editable: boolean;
	/** The table cell cursor / range (Table Layout commands act on it). */
	tableEditorState?: TableCellEditorState | null;
	/** The element the viewer's table view options (View Gridlines) are mirrored onto. */
	viewRootRef?: RefObject<HTMLElement | null>;
	/** Make these cells the table's cell selection (Table Layout > Select). */
	selectTableCells?: (state: TableCellEditorState) => void;
	updateElementById: (elementId: string, updates: Partial<PptxElement>) => void;
	/** The whole selection and its one write, for the list galleries, which reach all of it. */
	selectedElements?: readonly PptxElement[];
	updateElementsById?: ElementOperations['updateElementsById'];
	/** Give a SmartArt diagram a layout, once the layout library is here. */
	switchSmartArtLayout?: (elementId: string, layout: string) => void;
	/** Replace one element on the active slide with one or more elements (e.g. Convert to Shapes). */
	replaceElement?: (elementId: string, elements: PptxElement[]) => void;
	/** Add an element on top of the active slide and select it (Draw Table beside a table). */
	insertElement?: (element: PptxElement) => void;
	/** Run a host command requested by a gallery/command button (e.g. SmartArt Text Pane). */
	onCommand?: (command: RibbonGalleryCommandId) => void;
	updateThemeColorScheme: (colorScheme: PptxThemeColorScheme) => Promise<void>;
	updateThemeFontScheme: (fontScheme: PptxThemeFontScheme) => Promise<void>;
	/** The slide being edited, for Background Styles' applied mark. */
	activeSlide?: PptxSlide | null | undefined;
	/** The viewer's Recent Colors, shown by the colour galleries (Shading, Pen Color). */
	recentColors?: readonly string[] | undefined;
	/** Adds a More Colors or Eyedropper pick to Recent Colors. */
	rememberColor?: ((hex: string) => void) | undefined;
	/** The Design galleries' hover preview and their effect and background commits. */
	deckStyle?: DeckStyleHost | undefined;
	/** Apply a whole theme (Design > Themes); without it a theme pick is ignored. */
	applyThemeData?: (
		colorScheme: PptxThemeColorScheme,
		fontScheme: PptxThemeFontScheme,
		themeName?: string,
	) => Promise<void>;
}

export function useRibbonGalleryCommands(
	input: UseRibbonGalleryCommandsInput,
): RibbonGalleryCommands {
	const {
		selectedElement,
		theme,
		themeColorMap,
		handlerRef,
		editable,
		tableEditorState,
		viewRootRef,
		selectTableCells,
		selectedElements,
		updateElementsById,
		updateElementById,
		switchSmartArtLayout,
		replaceElement,
		insertElement,
		onCommand,
		updateThemeColorScheme,
		updateThemeFontScheme,
		applyThemeData,
		activeSlide,
		deckStyle,
		recentColors,
		rememberColor,
	} = input;
	// The Table Design > Draw Borders pen: one per viewer, kept for its life.
	const [tablePen] = useState(createTableBorderPen);
	// Table view options (View Gridlines): a viewer preference, never written to the deck.
	const [tableView] = useState(createTableViewOptions);
	useEffect(() => {
		const root = viewRootRef?.current;
		return root ? bindTableViewOptions(tableView, root) : undefined;
	}, [tableView, viewRootRef]);
	// Read at render time: the handler is created by the load pipeline, which
	// also replaces `theme`, so a new handler always comes with a re-render.
	const handler = handlerRef.current;
	// While a hover preview shows, galleries are built from the original deck (stable tiles).
	const deck = galleryDeckView(deckStyle?.held(), { theme, themeColorMap, activeSlide });
	const context = useMemo<RibbonGalleryContext>(
		() => ({
			element: selectedElement ?? null,
			themeColorMap: deck.themeColorMap,
			theme: deck.theme,
			resolveStyleMatrix: handler
				? (styleXml, effectSchemeId) =>
						handler.resolveStyleMatrixReferences(styleXml, effectSchemeId)
				: undefined,
			selectedTableCells: tableLayoutCells(tableEditorState),
			activeSlide: deck.activeSlide ?? null,
			...(handler?.getThemeVariants().length ? { themeVariants: handler.getThemeVariants() } : {}),
			...(recentColors && { recentColors }),
			...(rememberColor && { rememberColor }),
			tablePen,
			tableView,
		}),
		[
			selectedElement,
			deck.themeColorMap,
			deck.theme,
			handler,
			tableEditorState,
			deck.activeSlide,
			recentColors,
			rememberColor,
			tablePen,
			tableView,
		],
	);
	const dispatch = useCallback(
		(result: RibbonGalleryApplyResult) => {
			if (!editable) {
				return;
			}
			if (deckStyle && commitsThroughDeckStyle(result)) {
				// Settles the hover preview itself, so the commit starts from the real slides. A theme
				// pick goes this way too: the pick arrives while its preview shows, and the theme
				// handlers would re-resolve from the theme of the last render, the PREVIEWED one, and
				// change nothing on the slides.
				void deckStyle.commit(result);
				return;
			}
			deckStyle?.endPreview();
			switch (result.kind) {
				case 'element': {
					const { elementId: id, patch } = result;
					const others = planGalleryFanOut(selectedElement, patch, selectedElements ?? []);
					if (updateElementsById && others.length > 0) {
						updateElementsById([{ id, patch }, ...others]);
					} else {
						updateElementById(id, patch);
					}
					return;
				}
				case 'smartArtLayout':
					switchSmartArtLayout?.(result.elementId, result.layout);
					return;
				case 'replaceElement':
					replaceElement?.(result.elementId, result.elements);
					return;
				case 'insertElement':
					insertElement?.(result.element);
					return;
				case 'command':
					onCommand?.(result.command);
					return;
				case 'tableSelection':
					selectTableCells?.({
						rowIndex: result.rowIndex,
						columnIndex: result.columnIndex,
						...(result.selectedCells && { selectedCells: result.selectedCells }),
					});
					return;
				case 'theme':
					void applyThemeData?.(result.colorScheme, result.fontScheme, result.name);
					return;
				case 'themeColorScheme':
					void updateThemeColorScheme(result.colorScheme);
					return;
				case 'themeFontScheme':
					void updateThemeFontScheme(result.fontScheme);
			}
		},
		[
			editable,
			selectedElement,
			selectedElements,
			updateElementsById,
			updateElementById,
			switchSmartArtLayout,
			replaceElement,
			insertElement,
			onCommand,
			selectTableCells,
			updateThemeColorScheme,
			updateThemeFontScheme,
			applyThemeData,
			deckStyle,
		],
	);
	const preview = useCallback(
		(result: RibbonGalleryApplyResult | null) => {
			if (editable) {
				deckStyle?.preview(result);
			}
		},
		[editable, deckStyle],
	);
	const endPreview = useCallback(() => deckStyle?.endPreview(), [deckStyle]);
	return useMemo(
		() => ({
			context,
			...(selectedElements && { selection: selectedElements }),
			editable,
			dispatch,
			preview,
			endPreview,
		}),
		[context, selectedElements, editable, dispatch, preview, endPreview],
	);
}
