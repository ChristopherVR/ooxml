import { designTextWidthEm } from '../text/index';
import {
	cellView,
	createCalcEngine,
	createConditionalFormatEvaluator,
	mergeView,
	overflowExtent,
	tableStyles,
	workbookFontFamily,
	wrappedLineCount,
	type CellView,
	type EdgeView,
	type FontView,
	type MeasureText,
} from '../xlsx/index';
import { escapeSvg, px } from './svg';
import type { SheetArea } from './sheet-picture';

/** Excel keeps this much room between a cell's text and its edges. */
const PADDING_PX = 3;
const LINE_HEIGHT = 1.22;
const GRID_LINE = '#d4d4d4';
const MAX_CELLS = 20_000;
const MAX_TEXT = 1_000;

/** Rough advances, in ems, for the letters of a font without measured ones. */
const roughEm = (letter: string) =>
	letter > '\u2e7f'
		? 1
		: /[\s.,:;'|!()/\-]/.test(letter)
			? 0.28
			: /[A-Z%@&mw]/.test(letter)
				? 0.62
				: 0.49;

/** The width of cell text without a canvas: the font's measured advances, else rough ones. */
export const estimateText: MeasureText = (text, { family, sizePx, bold }) =>
	(designTextWidthEm(text, family, bold) ??
		[...text].reduce((sum, letter) => sum + roughEm(letter), 0)) * sizePx;

function lineSvg(edge: EdgeView, x: number, y: number, toX: number, toY: number): string {
	const line = (dx: number, dy: number, width: number) =>
		`<path d="M${px(x + dx)} ${px(y + dy)}L${px(toX + dx)} ${px(toY + dy)}" ` +
		`stroke="${escapeSvg(edge.color)}" stroke-width="${px(width)}"${dash}/>`;
	const w = edge.widthPx;
	const dash =
		edge.style === 'dotted'
			? ` stroke-dasharray="${px(w)} ${px(w)}"`
			: edge.style === 'dashed'
				? ` stroke-dasharray="${px(3 * w)} ${px(2 * w)}"`
				: '';
	if (edge.style !== 'double') return line(0, 0, w);
	const [dx, dy] = x === toX ? [1, 0] : [0, 1];
	return line(-dx!, -dy!, 1) + line(dx!, dy!, 1);
}

/** The lines wrapped text takes in `width`; the count agrees with Excel's row AutoFit. */
function wrapped(text: string, width: number, font: FontView, widthOf: MeasureText): string[] {
	const lines: string[] = [];
	for (const paragraph of text.split(/\r?\n/)) {
		if (wrappedLineCount(paragraph, width, (part) => widthOf(part, font)) === 1) {
			lines.push(paragraph);
			continue;
		}
		let line = '';
		for (const word of paragraph.split(/(?<=\s)/)) {
			if (line && widthOf((line + word).trimEnd(), font) > width) {
				lines.push(line.trimEnd());
				line = '';
			}
			line += word;
		}
		lines.push(line);
	}
	return lines;
}

const fontAttributes = (font: FontView): string =>
	`font-family="${escapeSvg(workbookFontFamily(font.family))}" font-size="${px(font.sizePx)}" fill="${escapeSvg(font.color)}"` +
	(font.bold ? ' font-weight="700"' : '') +
	(font.italic ? ' font-style="italic"' : '') +
	(font.underline || font.strike
		? ` text-decoration="${[font.underline && 'underline', font.strike && 'line-through'].filter(Boolean).join(' ')}"`
		: '');

function textSvg(
	view: CellView,
	cell: { x: number; y: number; w: number; h: number },
	/** Where the text may reach over empty neighbours. */
	room: { left: number; right: number },
	id: string,
	widthOf: MeasureText,
): string {
	const { font } = view;
	let text = view.text.slice(0, MAX_TEXT);
	const inner = cell.w - 2 * PADDING_PX - view.indentPx;
	// A number that does not fit its column shows as number signs, as in the sheet.
	if (view.isNumber && !view.rotation && !view.wrap && widthOf(text, font) > cell.w)
		text = '#'.repeat(Math.max(1, Math.floor(inner / Math.max(1, widthOf('#', font)))));
	const lines = view.wrap ? wrapped(text, inner, font, widthOf) : [text.replace(/\r?\n/g, ' ')];
	const lineHeight = font.sizePx * LINE_HEIGHT;
	const height = lines.length * lineHeight;
	const top =
		view.vAlign === 'top' || height > cell.h
			? cell.y + 1
			: view.vAlign === 'bottom'
				? cell.y + cell.h - height - 1
				: cell.y + (cell.h - height) / 2;
	const [anchor, x] =
		view.hAlign === 'right'
			? ['end', cell.x + cell.w - PADDING_PX - view.indentPx]
			: view.hAlign === 'center' || view.hAlign === 'centerContinuous'
				? ['middle', cell.x + cell.w / 2]
				: ['start', cell.x + PADDING_PX + view.indentPx];
	const spans = lines.map((line, index) => {
		const y = top + index * lineHeight + font.sizePx * 0.95;
		const content =
			view.rich && lines.length === 1 && text === view.text
				? view.rich
						.map((run) => `<tspan ${fontAttributes(run.font)}>${escapeSvg(run.text)}</tspan>`)
						.join('')
				: escapeSvg(line);
		return `<text x="${px(x)}" y="${px(y)}" text-anchor="${anchor}" style="white-space:pre">${content}</text>`;
	});
	const turn = view.rotation
		? ` transform="rotate(${px(-view.rotation)} ${px(cell.x + cell.w / 2)} ${px(cell.y + cell.h / 2)})"`
		: '';
	const clip = view.rotation
		? { left: cell.x, right: cell.x + cell.w }
		: { left: Math.min(room.left, cell.x), right: Math.max(room.right, cell.x + cell.w) };
	return (
		`<clipPath id="${id}"><rect x="${px(clip.left)}" y="${px(cell.y)}" width="${px(clip.right - clip.left)}" height="${px(cell.h)}"/></clipPath>` +
		`<g clip-path="url(#${id})"><g ${fontAttributes(font)}${turn}>${spans.join('')}</g></g>`
	);
}

function fillOf(view: CellView): string | undefined {
	const { fill } = view;
	if (!fill) return undefined;
	if ('background' in fill) return fill.background;
	return 'pattern' in fill ? fill.bg : fill.paint?.stops[0]?.color;
}

/** The cells of the area: fills, gridlines, borders and text, as the grid shows them. */
export function cellsSvg(
	{ workbook, sheet, index, range, metrics }: SheetArea,
	widthOf: MeasureText,
): string {
	const calc = createCalcEngine(workbook);
	const formats = sheet.conditionalFormats?.length
		? createConditionalFormatEvaluator(workbook, index, (formula, at) => calc.evaluate(formula, at))
		: undefined;
	const tableStyle = sheet.tables.length ? tableStyles(workbook, sheet) : undefined;
	const fills: string[] = [];
	const lines: string[] = [];
	const borders: string[] = [];
	const texts: string[] = [];
	let cells = 0;
	for (let row = range.start.row; row <= range.end.row; row++) {
		if (!metrics.rowHeight(row)) continue;
		for (let col = range.start.col; col <= range.end.col; col++) {
			if (!metrics.colWidth(col)) continue;
			if (++cells > MAX_CELLS) break;
			const merge = mergeView(sheet, row, col);
			if (merge.hidden) continue;
			const x = metrics.colLeft(col);
			const y = metrics.rowTop(row);
			const last = merge.range?.end ?? { row, col };
			const w = metrics.colLeft(last.col) + metrics.colWidth(last.col) - x;
			const h = metrics.rowTop(last.row) + metrics.rowHeight(last.row) - y;
			const style = tableStyle?.(row, col);
			const view = cellView(workbook, index, row, col, formats, style ? { tableStyle: style } : {});
			const fill = fillOf(view);
			const box = `x="${px(x)}" y="${px(y)}" width="${px(w)}" height="${px(h)}"`;
			if (fill) fills.push(`<rect ${box} fill="${escapeSvg(fill)}"/>`);
			else if (sheet.view.showGridLines)
				lines.push(`<path d="M${px(x + w - 0.5)} ${px(y)}v${px(h - 0.5)}h${px(-w)}"/>`);
			if (view.dataBar)
				fills.push(
					`<rect x="${px(x + 1 + (view.dataBar.start ?? 0) * (w - 2))}" y="${px(y + 1)}" width="${px(view.dataBar.fraction * (w - 2))}" height="${px(h - 2)}" fill="${escapeSvg(view.dataBar.color)}"/>`,
				);
			const { top, right, bottom, left } = view.borders;
			if (top) borders.push(lineSvg(top, x, y, x + w, y));
			if (right) borders.push(lineSvg(right, x + w, y, x + w, y + h));
			if (bottom) borders.push(lineSvg(bottom, x, y + h, x + w, y + h));
			if (left) borders.push(lineSvg(left, x, y, x, y + h));
			if (!view.text) continue;
			const room =
				view.overflow && !view.wrap && !merge.range
					? overflowExtent(sheet, metrics, row, col, widthOf(view.text, view.font), view.hAlign)
					: { left: x, right: x + w };
			texts.push(textSvg(view, { x, y, w, h }, room, `c${row}-${col}`, widthOf));
		}
	}
	return (
		fills.join('') +
		`<g fill="none" stroke="${GRID_LINE}">${lines.join('')}</g>` +
		`<g fill="none">${borders.join('')}</g>${texts.join('')}`
	);
}
