/**
 * A whole table's text, seen as the `TextStyle` a text box has: what the Format
 * pane compares across a selection, and how a text change made on one element
 * reaches every cell of a table.
 *
 * @module render/inspector/table-text-style
 */
import type { PptxElement, TextStyle } from 'ooxml-core/pptx';

import { tableCellsTextFormat, tableCellsTextStylePatch } from '../table-cells-format';
import type { TableCellsFontUpdate } from '../table-cells-format';

const PT_PER_PX = 72 / 96;
/** The fields a cell takes as they are. */
const SAME_KEYS = [
	'bold',
	'italic',
	'underline',
	'strikethrough',
	'color',
	'fontFamily',
	'highlightColor',
	'characterSpacing',
	'textShadowColor',
	'textShadowBlur',
	'textShadowOffsetX',
	'textShadowOffsetY',
] as const;
const CELL_ALIGNMENTS: readonly unknown[] = ['left', 'center', 'right', 'justify'];

/** The first cell's format, as a text box would hold it; `undefined` for any other element. */
export function tableTextStyleOf(element: PptxElement): Partial<TextStyle> | undefined {
	if (element.type !== 'table' || !element.tableData) {
		return undefined;
	}
	const { bold, italic, underline, strikethrough, fontFamily, color, fontSize } =
		tableCellsTextFormat(element);
	const cell = element.tableData.rows
		.flatMap((row) => row.cells)
		.find((item) => !item.hMerge && !item.vMerge);
	return {
		bold,
		italic,
		underline,
		strikethrough,
		fontFamily,
		color,
		fontSize: fontSize === undefined ? undefined : fontSize / PT_PER_PX,
		align: cell?.style?.align ?? 'left',
	};
}

/** The patch a text change makes on every cell of a table; empty when none of it applies. */
export function tableTextStylePatch(
	element: PptxElement,
	change: Partial<TextStyle>,
): Partial<PptxElement> {
	if (element.type !== 'table') {
		return {};
	}
	const update: Record<string, unknown> = {};
	for (const key of SAME_KEYS) {
		if (key in change) {
			update[key] = change[key];
		}
	}
	if (change.fontSize) {
		update.fontSize = Math.round(change.fontSize * PT_PER_PX * 100) / 100;
	}
	if (CELL_ALIGNMENTS.includes(change.align)) {
		update.align = change.align;
	}
	return tableCellsTextStylePatch(element, undefined, update as TableCellsFontUpdate);
}
