import {
	parseColor,
	staticPdfText,
	wrapPdfText,
	type PdfFontSet,
	type PdfVectorPage,
} from '../../pdf/write';
import type { PixelBox } from '../layout/anchors';
import type { BordersView, CellView, EdgeView, FontView } from '../layout/types';
import { formatGeneral } from '../numfmt/general';
import { CALC_CELL_PADDING } from './calc-print';

export function fillRect(page: PdfVectorPage, box: PixelBox, color: string): void {
	const ink = parseColor(color);
	if (!ink || ink.a === 0) return;
	page.fillColor(ink.r, ink.g, ink.b);
	page.rect(box.x, box.y, box.w, box.h);
	page.op('f');
}

function paintEdge(
	page: PdfVectorPage,
	edge: EdgeView,
	x: number,
	y: number,
	toX: number,
	toY: number,
): void {
	const color = parseColor(edge.color);
	if (!color) return;
	page.strokeColor(color.r, color.g, color.b);
	const width = edge.widthPx;
	const dash =
		edge.style === 'dotted'
			? [width, width]
			: edge.style === 'dashed'
				? [3 * width, 2 * width]
				: [];
	const double = edge.style === 'double';
	page.lineStyle(double ? width / 3 : width, 0, 0, dash);
	const offsetX = x === toX && double ? width / 3 : 0;
	const offsetY = y === toY && double ? width / 3 : 0;
	for (const side of double ? [-1, 1] : [0]) {
		page.op(
			`${x + side * offsetX} ${y + side * offsetY} m ${toX + side * offsetX} ${toY + side * offsetY} l S`,
		);
	}
}

const GRID_LINE: EdgeView = { widthPx: 0.5, style: 'solid', color: '#d9d9d9' };

export interface PdfCellView extends CellView {
	numberOverflow?: string;
}

export function paintCellEdge(
	page: PdfVectorPage,
	edge: EdgeView | undefined,
	gridLines: boolean,
	x: number,
	y: number,
	toX: number,
	toY: number,
): void {
	const line = edge ?? (gridLines ? GRID_LINE : undefined);
	if (line) paintEdge(page, line, x, y, toX, toY);
}

export function paintCellBorders(
	page: PdfVectorPage,
	edges: BordersView,
	{ x, y, w, h }: PixelBox,
	gridLines: boolean,
): void {
	paintCellEdge(page, edges.top, gridLines, x, y, x + w, y);
	paintCellEdge(page, edges.right, gridLines, x + w, y, x + w, y + h);
	paintCellEdge(page, edges.bottom, gridLines, x, y + h, x + w, y + h);
	paintCellEdge(page, edges.left, gridLines, x, y, x, y + h);
}

export function paintCellSurface(
	page: PdfVectorPage,
	view: CellView,
	box: PixelBox,
	warn: (message: string) => void,
): void {
	const { x, y, w, h } = box;
	if (view.fill) {
		if ('background' in view.fill) fillRect(page, box, view.fill.background);
		else if ('pattern' in view.fill) {
			fillRect(page, box, view.fill.bg);
			warn('Patterned cell fills use their background colour.');
		} else warn('Gradient cell fills were left out.');
	}
	if (view.dataBar) {
		const { start = 0, fraction, color } = view.dataBar;
		fillRect(page, { x: x + w * start, y: y + 2, w: w * fraction, h: Math.max(0, h - 4) }, color);
	}
	const edges = view.borders;
	if (edges.diagonalUp) paintEdge(page, edges.diagonalUp, x, y + h, x + w, y);
	if (edges.diagonalDown) paintEdge(page, edges.diagonalDown, x, y, x + w, y + h);
}

export function paintCellText(
	page: PdfVectorPage,
	view: PdfCellView,
	box: PixelBox,
	fonts: PdfFontSet,
	warn: (message: string) => void,
	spillBounds?: (textWidth: number) => { left: number; right: number },
	calcProfile = false,
	clip = box,
): void {
	if (!view.text) return;
	const font: FontView = view.font;
	const { x, y, w, h } = box;
	const padding = calcProfile ? CALC_CELL_PADDING : 3;
	const available = Math.max(0, w - 2 * padding - view.indentPx);
	const style = { family: font.family, size: font.sizePx, bold: font.bold, italic: font.italic };
	const measure = (text: string) => staticPdfText(text, style, fonts).width;
	if (view.shrink && !view.wrap) {
		const fullWidth = measure(view.text);
		if (fullWidth > available) style.size = Math.max(1, (style.size * available) / fullWidth);
	}
	let source = view.verticalText ? [...view.text].join('\n') : view.text;
	if (
		view.generalValue !== undefined &&
		!view.wrap &&
		!view.rotation &&
		measure(source) > available
	) {
		for (let width = 11; width >= 1; width--) {
			const formatted = formatGeneral(view.generalValue, width);
			if (measure(formatted) <= available) {
				source = formatted;
				break;
			}
		}
	}
	if (view.isNumber && !view.wrap && !view.rotation && measure(source) > available)
		source =
			view.numberOverflow ??
			'#'.repeat(Math.max(1, Math.floor(available / Math.max(1, measure('#')))));
	const lines = view.wrap ? wrapPdfText(source, available, measure) : source.split(/\r\n|\r|\n/);
	const calcMultiline = calcProfile && !view.verticalText && lines.length > 1;
	const face =
		calcMultiline && view.wrap && fonts.has(font.family)
			? fonts.pick(font.family, font.bold, font.italic, '')?.font
			: undefined;
	const lineHeight =
		style.size * (face ? (face.ascent - face.descent) / face.unitsPerEm : calcMultiline ? 1 : 1.2);
	const textHeight = lines.length * lineHeight;
	const top =
		view.vAlign === 'center'
			? (h - textHeight) / 2
			: view.vAlign === 'bottom'
				? h - textHeight - 1
				: 1;
	const firstBaseline =
		y + (calcProfile && view.vAlign === 'center' ? top : Math.max(1, top)) + style.size * 0.92;
	const ink = parseColor(font.color);
	const spill = spillBounds?.(
		lines.reduce((widest, line) => Math.max(widest, measure(line)), 0) +
			2 * padding +
			view.indentPx,
	);
	page.save();
	page.rect(spill?.left ?? clip.x, clip.y, spill ? spill.right - spill.left : clip.w, clip.h);
	page.op('W n');
	if (view.rotation) {
		const radians = (-view.rotation * Math.PI) / 180;
		const centerX = x + w / 2;
		const centerY = y + h / 2;
		page.concat([1, 0, 0, 1, centerX, centerY]);
		page.concat([
			Math.cos(radians),
			Math.sin(radians),
			-Math.sin(radians),
			Math.cos(radians),
			0,
			0,
		]);
		page.concat([1, 0, 0, 1, -centerX, -centerY]);
	}
	page.fillColor(ink?.r ?? 0, ink?.g ?? 0, ink?.b ?? 0);
	for (let line = 0; line < lines.length; line++) {
		const text = staticPdfText(lines[line]!, style, fonts);
		const left =
			view.hAlign === 'center' || view.hAlign === 'centerContinuous'
				? (w - text.width) / 2
				: view.hAlign === 'right'
					? w - padding - view.indentPx - text.width
					: padding + view.indentPx;
		if (
			!view.rotation &&
			clip !== box &&
			(x + left + text.width <= clip.x || x + left >= clip.x + clip.w)
		)
			continue;
		const baseline = firstBaseline + line * lineHeight;
		if (!view.rotation && baseline > y + h + style.size) break;
		if (text.missingGlyphs) warn('Some cell characters have no available font.');
		text.paint(page, x + left, baseline);
		for (const offset of [
			...(font.underline ? [style.size * 0.1] : []),
			...(font.underline === 'double' ? [style.size * 0.22] : []),
			...(font.strike ? [-style.size * 0.3] : []),
		]) {
			page.rect(x + left, baseline + offset, text.width, style.size * 0.06);
			page.op('f');
		}
	}
	page.restore();
	if (view.rich) warn('Rich cell text uses the cell font.');
}
