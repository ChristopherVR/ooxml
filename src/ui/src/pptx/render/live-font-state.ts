/**
 * What the Font family and size boxes of the Home tab show: the font of the text selected in the
 * open editor or of the run at its caret, else of all the text of the element in front (or of the
 * selected cells of a table). That is the text a pick changes. A box is empty where it has several
 * fonts or sizes, and an empty box changes nothing until one is picked.
 *
 * @module render/live-font-state
 */
import type { PptxElement, TextSegment } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';
import type { TableCellRef } from 'ooxml-core/pptx/editor/render/table-cells-text-style';

import { resolveDefaultFontFamily } from './font-catalog';
import { getInlineEditorSelectionResult } from './inline-editor-selection';
import { getActiveInlineListSelection } from './inline-list-controller';
import type { InlineTextSelection } from './inline-selection-utils';
import { createLiveReading } from './live-reading';
import type { LiveReading } from './live-reading';
import {
	elementAtLiveSelection,
	readLivePlainText,
	selectionFromTextRange,
} from './live-text-format';
import { contentSegmentsInSelection } from './selection-format-state';
import { tableCellsTextFormat } from './table-cells-format';
import { textFontSizePxToPt } from './text-format-presets';

/** What the two boxes read. */
export interface HomeFontSubject {
	/** The element the Home tab formats: the primary one of the selection. */
	element: PptxElement | null | undefined;
	themeFonts?: { heading?: string; body?: string };
	/** The selected cells of a table; none selected, all of them. */
	cells?: readonly TableCellRef[];
}

/** The common font and size in points; `''` where they differ, undefined where none is set. */
export interface HomeFont {
	fontFamily?: string;
	fontSize?: number | '';
}

/** The font of one run, or of one cell. */
export interface HomeOwnFont {
	family: string | undefined;
	/** Points. */
	size: number | undefined;
	/** What is drawn where `family` is not set. */
	inherited: string;
}

/** What text without a size of its own has, as in PowerPoint. */
export const INHERITED_FONT_SIZE = 18;

/** The runs being edited in `element`, the first selected; null when none is. */
function editedRuns(element: PptxElement): TextSegment[] | null {
	const list = getActiveInlineListSelection();
	if (list) {
		if (list.kind !== 'supported' || list.snapshot.elementId !== element.id) {
			return null;
		}
		const segments = list.snapshot.textSegments;
		const at = getInlineEditorSelectionResult(segments && [...segments], { preserveCaret: true });
		return at.kind === 'supported' && at.selection
			? contentSegmentsInSelection(segments, at.selection)
			: null;
	}
	const live = readLivePlainText(element);
	if (!live) {
		// The words that were selected when the user went to the Format pane.
		const held = elementAtLiveSelection(element);
		return held !== element && hasTextProperties(held) ? (held.textSegments ?? null) : null;
	}
	if (live.caret === undefined) {
		return null;
	}
	const { textSegments } = live.element;
	// A caret stands for the character before it, at the start of a paragraph for the one after it.
	const around = (from: number): InlineTextSelection | null =>
		selectionFromTextRange(textSegments ?? [], from, from + 1);
	const selection = live.selection ?? around(live.caret - 1) ?? around(live.caret);
	return selection && contentSegmentsInSelection(textSegments, selection);
}

/** The fonts of the text a pick on `subject` changes: of its runs, or of its cells. */
export function homeFontsOf({
	element,
	themeFonts,
	cells: selected,
}: HomeFontSubject): HomeOwnFont[] {
	if (!element) {
		return [];
	}
	const inherited = resolveDefaultFontFamily(
		(element as { placeholderType?: string }).placeholderType,
		themeFonts,
	);
	if (element.type === 'table') {
		const all = element.tableData?.rows.flatMap((row, index) =>
			row.cells.map((_cell, col): TableCellRef => ({ row: index, col })),
		);
		const cells = (selected?.length ? selected : all) ?? [];
		return cells.map((cell) => {
			const format = tableCellsTextFormat(element, [cell]);
			return { family: format.fontFamily, size: format.fontSize, inherited };
		});
	}
	if (!hasTextProperties(element)) {
		return [];
	}
	const edited = editedRuns(element);
	const runs = edited?.length ? edited : contentSegmentsInSelection(element.textSegments, null);
	const body = element.textStyle;
	return (runs.length ? runs : [undefined]).map((run) => {
		const px = run?.style?.fontSize ?? body?.fontSize;
		return {
			family: run?.style?.fontFamily ?? body?.fontFamily,
			size: px === undefined ? undefined : textFontSizePxToPt(px),
			inherited,
		};
	});
}

/** The font the Home tab shows for `subject`. */
export function homeFontAtLiveSelection(subject: HomeFontSubject | undefined): HomeFont {
	const fonts = subject ? homeFontsOf(subject) : [];
	const [first] = fonts;
	if (!first) {
		return {};
	}
	const several = (read: (font: HomeOwnFont) => unknown) => new Set(fonts.map(read)).size > 1;
	const fontFamily = several((font) => font.family ?? font.inherited) ? '' : first.family;
	const fontSize = several((font) => font.size ?? INHERITED_FONT_SIZE) ? '' : first.size;
	return {
		...(fontFamily === undefined ? {} : { fontFamily }),
		...(fontSize === undefined ? {} : { fontSize }),
	};
}

/** {@link homeFontAtLiveSelection} for one pair of boxes; it follows the caret. */
export const createLiveFont = (): LiveReading<HomeFontSubject, HomeFont> =>
	createLiveReading(homeFontAtLiveSelection, (font) => font);
