/**
 * Paints laid-out paragraphs and tables as PDF operators, with the geometry Print Layout gives
 * them (`print-layout.ts`, `print-table.ts`): paragraph borders and shading, cell shading and
 * borders inside each cell's box, cell content inset by its border and padding and aligned
 * vertically, clipped to the cell. Coordinates are CSS pixels, y down. DOM-free.
 */
import {
	cellVerticalOffset,
	paragraphBorderBands,
	paragraphFrameBounds,
	paragraphShadowRects,
	type LayoutBlockBox,
	type LayoutBorder,
	type LayoutFragment,
	type LayoutLine,
	type LayoutParagraphBox,
	type LayoutParagraphFrame,
	type LayoutTableBox,
} from '../layout/index';
import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { DocxPdfHooks } from './pdf-hooks';
import type { DocxPdfPictures } from './pdf-pictures';
import { cssRgba, fillWith, type DocxPdfText } from './pdf-text';
import { floorWordPdfPx, inWordPdfPagePoints, wordPdfPx } from './pdf-units';
import { wordPdfPageBaselinePx, wordPdfPageColumnPx } from './pdf-word-baseline';
import { paintNestedCellBorder } from './pdf-nested-cell-border';
import { paintPageCellBorders, paintPageCellShading } from './pdf-page-cell-border';
import { wordPdfLegacyCellColumnRows } from './pdf-word-baseline';
import { hasSingleLeadingSpace } from './pdf-leading-space';

export interface DocxPdfPainter {
	page: PdfVectorPage;
	text: DocxPdfText;
	pictures: DocxPdfPictures;
	legacyTables?: boolean;
	/** Inline shapes use the floating table's drawing coordinates. */
	inFloatingTable?: true;
	/** Tags, links and markup (`pdf-hooks.ts`); absent, blocks are only painted. */
	hooks?: DocxPdfHooks;
}

const borderWidth = (border: LayoutBorder | undefined) => (border ? border.widthPx : 0);

/** One border side as filled rectangles (double lines as two, dashes and dots as a stroke). */
export function drawBorder(
	page: PdfVectorPage,
	border: LayoutBorder | undefined,
	x: number,
	y: number,
	length: number,
	horizontal: boolean,
): void {
	if (!border || !(border.widthPx > 0) || !(length > 0)) return;
	const rgba = cssRgba(border.color) ?? cssRgba('#000000')!;
	if (rgba.a === 0) return;
	const width = border.widthPx;
	if (border.style === 'dashed' || border.style === 'dotted') {
		const dash = border.style === 'dotted' ? [width, width] : [width * 3, width * 2];
		page.withRgbPrecision(3, () => page.strokeColor(rgba.r, rgba.g, rgba.b));
		page.lineStyle(width, 0, 0, dash);
		const middle = width / 2;
		const n = (value: number) => Number(value.toFixed(3));
		page.op(
			horizontal
				? `${n(x)} ${n(y + middle)} m ${n(x + length)} ${n(y + middle)} l S`
				: `${n(x + middle)} ${n(y)} m ${n(x + middle)} ${n(y + length)} l S`,
		);
		return;
	}
	page.withRgbPrecision(3, () => page.fillColor(rgba.r, rgba.g, rgba.b));
	const bands =
		border.style === 'double' && width >= 3
			? [
					[0, width / 3],
					[(2 * width) / 3, width / 3],
				]
			: [[0, width]];
	for (const [offset, size] of bands)
		if (horizontal) page.rect(x, y + offset!, length, size!);
		else page.rect(x + offset!, y, size!, length);
	page.op('f');
}

/** Quantize solid paragraph, table, and text borders to Word's PDF device grid. */
function deviceBorder<T extends LayoutBorder>(border: T): T {
	return border.style === 'solid' ? { ...border, widthPx: floorWordPdfPx(border.widthPx) } : border;
}

/** Shading and borders inside a box `frame.widthPx` wide and `height` tall (a CSS border box). */
export function paragraphFrame(
	page: PdfVectorPage,
	frame: LayoutParagraphFrame,
	x: number,
	y: number,
	height: number,
	quantize = true,
) {
	const left = x + frame.leftPx;
	if (frame.shading && fillWith(page, frame.shading, 'transparent')) {
		page.rect(left, y, frame.widthPx, height);
		page.op('f');
	}
	if (!frame.borders) return;
	const borders: NonNullable<LayoutParagraphFrame['borders']> = {};
	for (const side of ['top', 'bottom', 'left', 'right'] as const) {
		const border = frame.borders[side];
		if (border) borders[side] = !quantize || border.compound ? border : deviceBorder(border);
	}
	for (const rect of paragraphShadowRects({ ...frame, borders }, height))
		drawBorder(
			page,
			{ widthPx: rect.heightPx, style: 'solid', color: rect.color },
			left + rect.xPx,
			y + rect.yPx,
			rect.widthPx,
			true,
		);
	for (const side of ['top', 'bottom', 'left', 'right'] as const) {
		const line = borders[side];
		if (!line) continue;
		const horizontal = side === 'top' || side === 'bottom';
		const reverse = side === 'right' || side === 'bottom';
		const length = horizontal ? frame.widthPx : height;
		const edge = horizontal ? y : left;
		const start = edge + (reverse ? (horizontal ? height : frame.widthPx) - line.widthPx : 0);
		if (!line.compound) {
			drawBorder(page, line, horizontal ? left : start, horizontal ? start : y, length, horizontal);
			continue;
		}
		for (const { offsetPx, widthPx } of paragraphBorderBands(line)) {
			const offset = start + offsetPx;
			drawBorder(
				page,
				{ ...line, widthPx },
				horizontal ? left : offset,
				horizontal ? offset : y,
				length,
				horizontal,
			);
		}
	}
}

/** Paint an isolated paragraph bottom rule in Word's physical page coordinates. */
function paintPageBottomRule(
	page: PdfVectorPage,
	box: LayoutParagraphBox,
	x: number,
	y: number,
	pageHeightPx: number,
): boolean {
	const frame = box.frame;
	const border = frame?.borders?.bottom;
	const line = box.lines.at(-1);
	if (
		!frame ||
		!border ||
		!line ||
		frame.shading ||
		frame.borders?.top ||
		frame.borders?.left ||
		frame.borders?.right ||
		border.style !== 'solid' ||
		border.compound ||
		border.shadow
	)
		return false;
	const width = floorWordPdfPx(border.widthPx);
	if (width <= 0) return true;
	const left = wordPdfPx(x) + wordPdfPx(frame.leftPx);
	const column = (px: number) => Math.fround(wordPdfPageColumnPx(px, page.width / 0.75) * 0.75);
	const row = (px: number) => (pageHeightPx - wordPdfPageBaselinePx(px, pageHeightPx)) * 0.75;
	const top = wordPdfPx(y + line.yPx + line.heightPx) + floorWordPdfPx(border.spacePx);
	const topPt = row(top);
	const bottomPt = row(top + width);
	const pageHeight = wordPdfPx(pageHeightPx) * 0.75;
	const height = Math.fround(pageHeight - bottomPt) - Math.fround(pageHeight - topPt);
	const native = (value: number) => Number(value.toPrecision(5));
	inWordPdfPagePoints(page, pageHeightPx, () => {
		if (!fillWith(page, border.color)) return;
		const xPt = column(left);
		page.rect(
			native(xPt),
			native(bottomPt),
			native(column(left + wordPdfPx(frame.widthPx)) - xPt),
			native(height),
		);
		page.op('f*');
	});
	return true;
}

function paintRunBorders(page: PdfVectorPage, line: LayoutLine, x: number, y: number): void {
	for (const [index, first] of line.fragments.entries()) {
		const border = first.textBorder;
		if (!border || line.fragments[index - 1]?.runIndex === first.runIndex) continue;
		let last = first;
		for (let cursor = index + 1; line.fragments[cursor]?.runIndex === first.runIndex; cursor++)
			last = line.fragments[cursor]!;
		const inset = border.widthPx + border.spacePx;
		const left = x + first.xPx - inset;
		const top = y + (first.topPx ?? 0) - inset;
		const width = last.xPx + last.widthPx - first.xPx + 2 * inset;
		const height = (first.boxHeightPx ?? line.heightPx) + 2 * inset;
		const edge = deviceBorder(border);
		const stroke = edge.widthPx;
		drawBorder(page, edge, left, top, width, true);
		drawBorder(page, edge, left, top + height - stroke, width, true);
		drawBorder(page, edge, left, top + stroke, height - 2 * stroke, false);
		drawBorder(page, edge, left + width - stroke, top + stroke, height - 2 * stroke, false);
	}
}

/** Paint contiguous fragments with equal backgrounds as one rectangle. */
function paintRunBackgrounds(page: PdfVectorPage, line: LayoutLine, x: number, y: number): void {
	let span: { color: string; left: number; right: number; top: number; height: number } | undefined;
	const flush = () => {
		if (!span || !fillWith(page, span.color, 'transparent')) return;
		page.rect(x + span.left, y + span.top, span.right - span.left, span.height);
		page.op('f');
	};
	for (const fragment of line.fragments) {
		const color = fragment.background;
		if (!color || fragment.object || fragment.contentControlTag || fragment.widthPx <= 0) {
			flush();
			span = undefined;
			continue;
		}
		const left = fragment.xPx;
		const right = left + fragment.widthPx;
		const top = fragment.topPx ?? 0;
		const height = fragment.boxHeightPx ?? line.heightPx;
		if (
			span &&
			span.color === color &&
			top === span.top &&
			height === span.height &&
			Math.abs(left - span.right) < 1e-6
		)
			span.right = right;
		else {
			flush();
			span = { color, left, right, top, height };
		}
	}
	flush();
}

export function paintParagraph(
	painter: DocxPdfPainter,
	box: LayoutParagraphBox,
	originX: number,
	originY: number,
	columnRows?: number,
	cellText = false,
): void {
	const { page, text, pictures, hooks } = painter;
	const x = originX + (box.xPx ?? 0);
	const y = originY + box.yPx;
	// Objects floating in table cells (`box.floats`) are on the page's floats, drawn with them.
	if (box.frame) {
		hooks?.decoration();
		const { topPx, heightPx } = paragraphFrameBounds(box.frame, box.heightPx);
		if (
			!text.pageHeightPx ||
			text.origin ||
			box.floating ||
			cellText ||
			!paintPageBottomRule(page, box, x, y, text.pageHeightPx)
		)
			paragraphFrame(page, box.frame, x, y + topPx, heightPx);
	}
	hooks?.beginParagraph(box, x, y);
	text.paragraphXPx = x;
	for (const line of box.lines) {
		const lineTop = y + line.yPx;
		if (line.emptyMark) {
			const mark = line.emptyMark;
			const markX = x + mark.xPx;
			const fragment = hooks?.fragment(box, mark, markX, lineTop, line) ?? mark;
			text.draw(page, fragment, markX, line, lineTop, 0, 'empty', columnRows);
		}
		if (
			line.fragments.some(
				(fragment) => fragment.background || fragment.textBorder || fragment.underline,
			)
		) {
			hooks?.decoration();
			paintRunBackgrounds(page, line, x, lineTop);
			paintRunBorders(page, line, x, lineTop);
			text.paintUnderlines(page, line, x, lineTop);
		}
		let wordBeforeSpaces: LayoutFragment | undefined;
		let listTabBeforeSpaces = false;
		const leadingSpace = hasSingleLeadingSpace(line);
		line.fragments.forEach((laid, index) => {
			if (laid.text !== ' ') {
				wordBeforeSpaces = laid.text.trim() && !laid.object ? laid : undefined;
				listTabBeforeSpaces = false;
			}
			if (laid.object?.noteSeparator) {
				hooks?.decoration();
				if (fillWith(page, laid.color ?? '#000000')) {
					page.rect(x + laid.xPx, lineTop + (laid.topPx ?? 0), laid.object.widthPx, 1);
					page.op('f');
				}
				return;
			}
			if (laid.contentControlTag) {
				hooks?.decoration();
				text.draw(page, laid, x + laid.xPx, line, lineTop, 0, undefined, columnRows);
				return;
			}
			const fragment = hooks ? hooks.fragment(box, laid, x + laid.xPx, lineTop, line) : laid;
			if (fragment.object) {
				const effectLeft = fragment.object.inlineEffectExtentPx?.left ?? 0;
				const picture =
					painter.inFloatingTable && fragment.object.chart?.shape
						? { ...fragment.object, inFloatingTable: true as const }
						: fragment.object;
				pictures.draw(
					page,
					picture,
					x + fragment.xPx + effectLeft,
					lineTop + (fragment.topPx ?? 0),
				);
				return;
			}
			const next = line.fragments[index + 1];
			const { listTab, ...laidText } = fragment;
			let writableTab = false;
			if (listTab) {
				let following = index + 1;
				while (line.fragments[following]?.text === ' ') following++;
				const word = line.fragments[following];
				writableTab = Boolean(word?.text.trim() && text.canWriteText(word));
				listTabBeforeSpaces = writableTab;
			}
			const authoredTab = fragment.authoredTab && fragment.widthPx > 0;
			if (
				!fragment.text &&
				!fragment.leader &&
				!writableTab &&
				!authoredTab &&
				!fragment.background
			)
				return;
			// A space fragment after a word is written with the word as its trailing space, stretched to
			// the space's laid-out width (justified lines widen it); its own fragment then draws only
			// its highlight and lines.
			const spaced = !!fragment.text.trim() && !!next?.text && !next.object && !next.text.trim();
			const gap = spaced
				? Math.max(0, next.xPx + next.widthPx - fragment.xPx - fragment.widthPx)
				: 0;
			// A single leading space and spaces after a list tab are separate PDF text.
			// Between words, the preceding word writes the first space.
			const extraSpace =
				fragment.text === ' ' &&
				!line.rightToLeft &&
				fragment.bidiDirection !== 'rtl' &&
				((index === 0 && leadingSpace) ||
					listTabBeforeSpaces ||
					(line.fragments[index - 1]?.text === ' ' &&
						wordBeforeSpaces &&
						wordBeforeSpaces.fontFamily === fragment.fontFamily &&
						wordBeforeSpaces.fontSizePt === fragment.fontSizePt &&
						wordBeforeSpaces.topPx === fragment.topPx));
			const { background, underline, ...ink } = laidText;
			text.draw(
				page,
				{
					...ink,
					...(authoredTab ? { text: ' ' } : {}),
					...(writableTab ? { listTab: true } : {}),
					...(background && background !== laid.background ? { background } : {}),
					...(underline && !laid.underline ? { underline } : {}),
				},
				x + fragment.xPx,
				line,
				lineTop,
				gap,
				extraSpace || authoredTab ? 'space' : undefined,
				columnRows,
			);
		});
		if (line.endMark) {
			const markX = x + line.endMark.xPx;
			const mark = hooks?.fragment(box, line.endMark, markX, lineTop, line) ?? line.endMark;
			text.draw(page, mark, markX, line, lineTop, 0, 'end', columnRows);
		}
	}
	hooks?.endParagraph();
}

type TableRow = LayoutTableBox['rows'][number];

function cellGeometry(box: LayoutTableBox, row: TableRow, cellIndex: number) {
	return (
		row.geometry?.[cellIndex] ?? {
			xPx: (cellIndex * (box.widthPx ?? 0)) / Math.max(1, row.cells.length),
			widthPx: (box.widthPx ?? 0) / Math.max(1, row.cells.length),
			paddingLeftPx: 0,
			paddingRightPx: 0,
			contentHeightPx: 0,
		}
	);
}

/**
 * Every cell's shading, before any row's text: a vertically merged cell draws its text down over
 * the rows it spans, and a later row's shading painted after it would cover that text.
 */
function paintCellShading(
	painter: DocxPdfPainter,
	box: LayoutTableBox,
	tableX: number,
	tableY: number,
	withText: boolean,
): void {
	const { page, hooks } = painter;
	const pageGrid = withText && !painter.text.origin;
	let started = false;
	for (const [rowIndex, row] of box.rows.entries()) {
		const bottomBorder =
			pageGrid && rowIndex === box.rows.length - 1
				? Math.max(0, ...(row.geometry ?? []).map((cell) => cell.borders?.bottom?.widthPx ?? 0))
				: 0;
		row.cells.forEach((_cell, cellIndex) => {
			const geometry = cellGeometry(box, row, cellIndex);
			if (!geometry.shading || !fillWith(page, geometry.shading, 'transparent')) return;
			if (!started) hooks?.decoration();
			started = true;
			const x = tableX + geometry.xPx;
			const y = tableY + row.yPx;
			const painted =
				pageGrid &&
				paintPageCellShading(
					page,
					painter.text.pageHeightPx,
					x,
					y,
					row.heightPx,
					geometry,
					cellIndex === row.cells.length - 1,
					bottomBorder,
				);
			if (!painted) {
				page.rect(x, y, geometry.widthPx, row.heightPx);
				page.op('f');
			}
		});
	}
	if (started) hooks?.close();
}

export function drawTableBorder(
	page: PdfVectorPage,
	line: LayoutBorder | undefined,
	x: number,
	y: number,
	length: number,
	horizontal: boolean,
): void {
	if (!line) return;
	if (!line.compound) {
		drawBorder(page, line, x, y, length, horizontal);
		return;
	}
	for (const { offsetPx, widthPx } of paragraphBorderBands(line)) {
		drawBorder(
			page,
			{ ...line, style: 'solid', widthPx },
			horizontal ? x : x + offsetPx,
			horizontal ? y + offsetPx : y,
			length,
			horizontal,
		);
	}
}

function paintTable(
	painter: DocxPdfPainter,
	box: LayoutTableBox,
	originX: number,
	originY: number,
	withText = true,
): void {
	const { page, hooks } = painter;
	const cellPainter: DocxPdfPainter = box.floating
		? { ...painter, inFloatingTable: true }
		: painter;
	const tableX = originX + (box.xPx ?? 0);
	const tableY = originY + box.yPx;
	hooks?.beginTable(box.blockId, withText, tableX, tableY, box.heightPx);
	paintCellShading(painter, box, tableX, tableY, withText);
	box.rows.forEach((row, rowIndex) => {
		const rowY = tableY + row.yPx;
		const lastRow = rowIndex === box.rows.length - 1;
		const previousRightCell = box.rows[rowIndex - 1]?.geometry?.at(-1);
		hooks?.beginRow(row, rowIndex, rowY);
		row.cells.forEach((paragraphs, cellIndex) => {
			hooks?.beginCell(cellIndex, tableX, rowY, row.heightPx);
			hooks?.decoration();
			const geometry = cellGeometry(box, row, cellIndex);
			const x = tableX + geometry.xPx;
			const width = geometry.widthPx;
			const height = row.heightPx;
			const borders = geometry.borders;
			const lastCell = cellIndex === row.cells.length - 1;
			const drawn = withText
				? !painter.text.origin &&
					paintPageCellBorders(
						page,
						painter.text.pageHeightPx,
						originX,
						tableX,
						rowY,
						height,
						geometry,
						{
							firstCell: cellIndex === 0,
							lastCell,
							firstRow: rowIndex === 0,
							lastRow,
							positionedByOffset: box.floating?.positionedByOffset === true,
							centeringAnchor: box.floating?.centeringAnchor,
							previousRightCell,
						},
					)
				: box.rows.length === 1 &&
					row.cells.length === 1 &&
					geometry.borderInsetsReserved &&
					paintNestedCellBorder(page, painter.text.pageHeightPx, x, rowY, width, height, borders);
			if (!drawn) {
				const resolve = (b: LayoutBorder | undefined) =>
					b ? (b.compound ? b : deviceBorder(b)) : undefined;
				const top = resolve(borders?.top);
				const bottom = resolve(borders?.bottom);
				const left = resolve(borders?.left);
				const right = resolve(borders?.right);
				drawTableBorder(page, top, x, rowY, width, true);
				drawTableBorder(
					page,
					left,
					x + (borderWidth(borders?.left) - borderWidth(left)) / 2,
					rowY,
					height,
					false,
				);
				if (lastCell)
					drawTableBorder(
						page,
						right,
						x + width - (borderWidth(borders?.right) + borderWidth(right)) / 2,
						rowY,
						height,
						false,
					);
				if (lastRow)
					drawTableBorder(page, bottom, x, rowY + height - borderWidth(bottom), width, true);
			}
			const offset = cellVerticalOffset(geometry, row.heightPx);
			const reserved = geometry.borderInsetsReserved;
			const contentX = x + (reserved ? 0 : borderWidth(borders?.left)) + geometry.paddingLeftPx;
			const contentY = rowY + (reserved ? 0 : borderWidth(borders?.top)) + offset;
			for (const nested of row.cellTables?.[cellIndex] ?? [])
				paintTable(painter, nested, x + geometry.paddingLeftPx, rowY + offset, false);
			if (withText && paragraphs.length) {
				// A vertical merge shows its text below its first row; other cells clip to their box.
				const clip = !(geometry.mergeRows && geometry.mergeRows > 1);
				const rotation = geometry.textRotation;
				hooks?.close();
				if (rotation) {
					page.save();
					page.rect(x, rowY, width, rotation.cellHeightPx);
					page.op('W n');
					const direction = rotation.degrees === 90 ? 1 : -1;
					const tx = x + rotation.xPx;
					const ty = rowY + rotation.yPx;
					page.concat([0, direction, -direction, 0, tx, ty]);
					const paint = () => {
						for (const paragraph of paragraphs)
							paintParagraph(painter, paragraph, 0, 0, undefined, true);
						hooks?.close();
					};
					if (hooks)
						hooks.withTransform((px, py) => [tx - py * direction, ty + px * direction], paint);
					else paint();
					page.restore();
				} else {
					if (clip) {
						page.save();
						page.rect(x, rowY, width, height);
						page.op('W n');
					}
					const columnRows =
						box.centered && painter.legacyTables
							? wordPdfLegacyCellColumnRows(contentX, (box.xPx ?? 0) < 0)
							: undefined;
					for (const paragraph of paragraphs)
						paintParagraph(
							cellPainter,
							paragraph,
							contentX,
							contentY,
							paragraph.xPx === undefined ? columnRows : undefined,
							true,
						);
					hooks?.close();
					if (clip) page.restore();
				}
			}
			hooks?.endCell();
		});
		hooks?.endRow();
	});
	hooks?.endTable();
}

export function paintBlock(
	painter: DocxPdfPainter,
	box: LayoutBlockBox,
	originX: number,
	originY: number,
): void {
	if (box.kind === 'paragraph') paintParagraph(painter, box, originX, originY);
	else paintTable(painter, box, originX, originY);
}
