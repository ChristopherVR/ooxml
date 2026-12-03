// Automatic row height: the tallest line stack of a row's cells, like Excel's AutoFit.
import { isCellError, type Cell, type CellValue, type Workbook } from '../model';
import { formatValue } from '../numfmt/index';
import { linkedDataCard, pictureView } from '../rich-values';
import { styleAt } from '../styles';
import type { MeasureText } from './autofit';
import { generalAlignment } from './cell-view';
import { MergeSweep } from './merge-sweep';
import { createColumnWidths } from './metrics';
import { cellFont, fontView, mergeFont } from './style-view';
import type { FontView } from './types';
import { COLUMN_PADDING_PX, INDENT_PX_PER_LEVEL } from './units';

/** Excel's row heights (points) for Calibri at common font sizes (points). */
const LINE_HEIGHTS: readonly [number, number][] = [
	[6, 8.25],
	[8, 11.25],
	[9, 12],
	[10, 12.75],
	[11, 15],
	[12, 15.75],
	[14, 18.75],
	[16, 21],
	[18, 23.25],
	[20, 26.25],
	[22, 28.5],
	[24, 31.5],
	[26, 33.75],
	[28, 36.75],
	[36, 46.5],
	[48, 63],
	[72, 93.75],
];

/** Points one line of text in a font of `sizePt` needs (interpolated, whole pixels). */
export function lineHeightPoints(sizePt: number): number {
	const first = LINE_HEIGHTS[0] as [number, number];
	const last = LINE_HEIGHTS[LINE_HEIGHTS.length - 1] as [number, number];
	let height: number;
	if (sizePt <= first[0]) height = (first[1] / first[0]) * sizePt;
	else if (sizePt >= last[0]) height = (last[1] / last[0]) * sizePt;
	else {
		let i = 1;
		while ((LINE_HEIGHTS[i] as [number, number])[0] < sizePt) i++;
		const [s0, h0] = LINE_HEIGHTS[i - 1] as [number, number];
		const [s1, h1] = LINE_HEIGHTS[i] as [number, number];
		height = h0 + ((h1 - h0) * (sizePt - s0)) / (s1 - s0);
	}
	// Row heights are whole pixels (0.75 pt at 96 dpi).
	return Math.max(0.75, Math.ceil(height / 0.75 - 1e-9) * 0.75);
}

/** How many lines `text` wraps into within `width` px (word wrap, explicit line breaks kept). */
export function wrappedLineCount(
	text: string,
	width: number,
	measure: (text: string) => number,
): number {
	let lines = 0;
	for (const paragraph of text.split(/\r?\n/)) {
		lines++;
		if (width <= 0) continue;
		let current = '';
		for (const word of paragraph.split(/(\s+)/)) {
			if (word === '') continue;
			const next = current + word;
			if (current.trim() === '' || measure(next) <= width) current = next;
			else {
				lines++;
				current = word.trimStart();
			}
			// A single word wider than the cell breaks by character.
			while (current.length > 1 && measure(current) > width) {
				let fit = 1;
				while (fit < current.length && measure(current.slice(0, fit + 1)) <= width) fit++;
				current = current.slice(fit);
				lines++;
			}
		}
	}
	return lines;
}

/**
 * The height in points that fits every cell of `row`, as Excel's row AutoFit computes it:
 * the largest font's line height, times the wrapped line count for cells with wrap text
 * (measured against the column width less the cell padding). Cells inside merges are ignored,
 * as Excel does. A row without text gets the sheet's default height. Line heights follow
 * Calibri metrics, so other fonts are approximate.
 */
export function autoFitRowHeight(
	workbook: Workbook,
	sheetIndex: number,
	row: number,
	measure: MeasureText,
): number {
	return fitRowHeights(workbook, sheetIndex, [row], measure).get(row) ?? 15;
}

interface FitStyleInfo {
	readonly wrap: boolean;
	readonly sizePt: number;
	readonly lineHeight: number;
	readonly numFmt: string;
	readonly plainFmt: boolean;
	readonly horizontal: string;
	readonly indent: number;
	readonly baseFont: ReturnType<typeof cellFont>;
	fontView?: FontView;
}

function cellTextForFit(
	workbook: Workbook,
	cell: Cell,
	numFmt: string,
	showFormulas: boolean,
	showZeros: boolean,
	fmtOpts: { date1904: boolean },
): string {
	if (showFormulas && cell.formula !== undefined) return `=${cell.formula}`;
	const value: CellValue = cell.value;
	if (cell.inCellPicture || cell.valueMetadata !== undefined || isCellError(value)) {
		const picture = pictureView(workbook, cell);
		const linked = linkedDataCard(workbook, cell);
		if (picture || linked) return linked?.text ?? '';
	}
	if (value === null || value === '') return '';
	if (typeof value === 'number' && value === 0 && !showZeros) return '';
	if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
	if (isCellError(value)) return value.error;
	return formatValue(value, numFmt, fmtOpts).text;
}

/**
 * {@link autoFitRowHeight} for many rows of one sheet at once (a missing sheet gives an empty
 * map). The column widths and the merges are read once for all of `rows`, so the cost follows
 * the cells of those rows, not the size of the sheet.
 */
export function fitRowHeights(
	workbook: Workbook,
	sheetIndex: number,
	rows: Iterable<number>,
	measure: MeasureText,
	print?: {
		columnWidth: (col: number) => number;
		wrappedHeight?: (row: number, sizePt: number, lines: number, font: FontView) => number;
		/** The printed height of one line in a cell's font, when it differs from the screen. */
		lineHeight?: (sizePt: number, font: FontView) => number | undefined;
		literalLineBreaks?: boolean;
	},
): Map<number, number> {
	const heights = new Map<number, number>();
	const sheet = workbook.sheets[sheetIndex];
	if (!sheet) return heights;
	const filled: number[] = [];
	const seen = new Set<number>();
	for (const row of rows) {
		if (seen.has(row)) continue;
		seen.add(row);
		if (sheet.rows.get(row)?.size) filled.push(row);
		else heights.set(row, sheet.defaultRowHeight);
	}
	// The sweep visits the rows top to bottom and holds only the merges covering the current one.
	filled.sort((a, b) => a - b);
	const merges = new MergeSweep(sheet.merges);
	const showFormulas = sheet.view.showFormulas === true;
	const showZeros = sheet.view.showZeros;
	const fmtOpts = { date1904: workbook.date1904 };
	const defaultFont = workbook.styles[0]?.font ?? {};
	const styleCache = new Map<number, FitStyleInfo>();
	const styleInfo = (styleId: number): FitStyleInfo => {
		let info = styleCache.get(styleId);
		if (!info) {
			const style = styleAt(workbook, styleId);
			const baseFont = cellFont(style.font, defaultFont);
			const sizePt = baseFont.size && baseFont.size > 0 ? baseFont.size : 11;
			const alignment = style.alignment;
			const horizontal = alignment?.horizontal ?? 'general';
			const wrap =
				alignment?.wrapText === true || horizontal === 'justify' || horizontal === 'distributed';
			const numFmt = style.numFmt || 'General';
			const view = print?.lineHeight ? fontView(baseFont, workbook.theme) : undefined;
			info = {
				wrap,
				sizePt,
				lineHeight: (view && print?.lineHeight?.(sizePt, view)) ?? lineHeightPoints(sizePt),
				numFmt,
				plainFmt: numFmt === 'General' || numFmt === '@',
				horizontal,
				indent: alignment?.indent ?? 0,
				baseFont,
				...(view && { fontView: view }),
			};
			styleCache.set(styleId, info);
		}
		return info;
	};
	// Only wrapped text needs the column widths, so they are read on first use.
	let colWidth = print?.columnWidth;
	for (const row of filled) {
		merges.moveTo(row);
		let tallest = 0;
		const rowCells = sheet.rows.get(row);
		if (rowCells) {
			for (const [col, cell] of rowCells) {
				const cover = merges.at(col);
				if (cover.spanned) continue;
				const info = styleInfo(cell.styleId ?? 0);
				const hasFormulaText = showFormulas && cell.formula !== undefined;
				const value = cell.value;
				const literalLines =
					print?.literalLineBreaks &&
					cell.formula === undefined &&
					!cell.richText?.length &&
					typeof value === 'string'
						? value.split(/\r\n|\r|\n/u).length
						: 1;
				// Fast path: non-wrapped, non-richText cell without rich values.
				if (!info.wrap && !cell.richText?.length && literalLines === 1) {
					if (!hasFormulaText) {
						if (cell.inCellPicture || cell.valueMetadata !== undefined || isCellError(value)) {
							const picture = pictureView(workbook, cell);
							const linked = linkedDataCard(workbook, cell);
							if (picture || linked) {
								if (!linked?.text) continue;
							}
						} else {
							if (value === null || value === '') continue;
							if (typeof value === 'number' && value === 0 && !showZeros) continue;
							if (
								!info.plainFmt &&
								typeof value !== 'boolean' &&
								!formatValue(value, info.numFmt, fmtOpts).text
							)
								continue;
						}
					}
					if (info.lineHeight > tallest) tallest = info.lineHeight;
					continue;
				}
				const text = cellTextForFit(workbook, cell, info.numFmt, showFormulas, showZeros, fmtOpts);
				if (!text) continue;
				let sizePt = info.sizePt;
				if (cell.richText?.length && typeof value === 'string') {
					sizePt = 0;
					for (const run of cell.richText) {
						const merged = mergeFont(info.baseFont, run.font);
						const pt = merged.size && merged.size > 0 ? merged.size : 11;
						if (pt > sizePt) sizePt = pt;
					}
				}
				let lines = literalLines;
				if (info.wrap) {
					colWidth ??= createColumnWidths(sheet, { zoom: 100 });
					const hAlign =
						info.horizontal !== 'general'
							? info.horizontal
							: hasFormulaText
								? 'left'
								: generalAlignment(value);
					const indentable = hAlign === 'left' || hAlign === 'right' || hAlign === 'distributed';
					const indentPx = indentable ? info.indent * INDENT_PX_PER_LEVEL : 0;
					const width = colWidth(col) - COLUMN_PADDING_PX - 1 - indentPx;
					const fv = (info.fontView ??= fontView(info.baseFont, workbook.theme));
					lines = wrappedLineCount(text, width, (t) => measure(t, fv));
				}
				const height =
					lines > 1 && print?.wrappedHeight
						? print.wrappedHeight(
								row,
								sizePt,
								lines,
								(info.fontView ??= fontView(info.baseFont, workbook.theme)),
							)
						: lines * (sizePt === info.sizePt ? info.lineHeight : lineHeightPoints(sizePt));
				if (height > tallest) tallest = height;
			}
		}
		heights.set(row, tallest > 0 ? tallest : sheet.defaultRowHeight);
	}
	return heights;
}

/** A font-size based text measure (px) for when no real text measurement is available. */
export const approximateMeasure: MeasureText = (text, font) =>
	text.length * font.sizePx * (font.bold ? 0.58 : 0.53);
