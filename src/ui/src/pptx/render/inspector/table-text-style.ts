/**
 * A whole table's text, seen as the `TextStyle` a text box has: what the Format
 * pane compares across a selection, and how a text change made on one element
 * reaches every cell of a table.
 *
 * @module render/inspector/table-text-style
 */
import { themeColorRefFromColorChoice } from 'ooxml-core/pptx';
import type { PptxElement, TablePptxElement, TextStyle, XmlObject } from 'ooxml-core/pptx';
import {
	applyTableCellsParagraphLayout,
	TABLE_CELL_LAYOUT_KEYS,
} from 'ooxml-core/pptx/editor/render/table-cells-text-style';
import type {
	TableCellParagraphLayout,
	TableCellRef,
} from 'ooxml-core/pptx/editor/render/table-cells-text-style';

import {
	ensureArray,
	getTblFromRawXml,
	tableCellsTextFormat,
	tableCellsTextStylePatch,
} from '../table-cells-format';
import type { TableCellsFontUpdate } from '../table-cells-format';

const PT_PER_PX = 72 / 96;
/** The fields a cell takes as they are. */
const SAME_KEYS = [
	'bold',
	'italic',
	'underline',
	'strikethrough',
	'color',
	'colorRef',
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
		colorRef: color === undefined ? undefined : firstRunColorRef(element),
		fontSize: fontSize === undefined ? undefined : fontSize / PT_PER_PX,
		align: cell?.style?.align ?? 'left',
		...tableParagraphLayout(cell?.paragraphs?.[0] ?? {}),
	};
}

/** The spacing, indents and direction of a paragraph: what of its style a table cell's paragraph can have. */
export function tableParagraphLayout(style: Partial<TextStyle>): TableCellParagraphLayout {
	return Object.fromEntries(
		TABLE_CELL_LAYOUT_KEYS.filter((key) => key in style).map((key) => [key, style[key]]),
	);
}

/**
 * The theme colour of the first cell's first run. A run keeps only the colour it resolved to, and
 * the markup is what every edit of a cell keeps in step, so the link is read there.
 */
function firstRunColorRef(element: TablePptxElement): TextStyle['colorRef'] {
	const rows = element.tableData?.rows ?? [];
	const row = rows.findIndex((item) => item.cells.some((cell) => !cell.hMerge && !cell.vMerge));
	const col = rows[row]?.cells.findIndex((cell) => !cell.hMerge && !cell.vMerge) ?? -1;
	const cell = rows[row]?.cells[col];
	const segment = cell?.textSegments?.find((item) => !item.isParagraphBreak && !item.isLineBreak);
	if (segment || !element.rawXml) {
		return segment?.style?.colorRef ?? cell?.style?.colorRef;
	}
	const list = (parent: XmlObject | undefined, name: string): XmlObject[] =>
		ensureArray(parent?.[name] as XmlObject | XmlObject[] | undefined);
	const table = getTblFromRawXml(element.rawXml);
	const body = list(list(table, 'a:tr')[row], 'a:tc')[col]?.['a:txBody'] as XmlObject | undefined;
	for (const paragraph of list(body, 'a:p')) {
		const run = list(paragraph, 'a:r')[0];
		if (run) {
			const properties = run['a:rPr'] as XmlObject | undefined;
			return themeColorRefFromColorChoice(properties?.['a:solidFill'] as XmlObject | undefined);
		}
	}
	return cell?.style?.colorRef;
}

/**
 * The patch a text change makes on the given cells of a table, or on every cell; empty when none
 * of it applies.
 */
export function tableTextStylePatch(
	element: PptxElement,
	change: Partial<TextStyle>,
	cells?: readonly TableCellRef[],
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
	const patch = tableCellsTextStylePatch(element, cells, update as TableCellsFontUpdate);
	const layout = tableParagraphLayout(change);
	if (Object.keys(layout).length === 0 || !element.tableData) {
		return patch;
	}
	const { tableData, rawXml } = applyTableCellsParagraphLayout(
		{ ...element, ...patch } as TablePptxElement,
		cells,
		layout,
	);
	return { tableData, ...(rawXml ? { rawXml } : {}) } as Partial<PptxElement>;
}
