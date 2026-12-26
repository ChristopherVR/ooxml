/**
 * Paints laid-out paragraphs and tables as PDF operators, with the geometry Print Layout gives
 * them (`print-layout.ts`, `print-table.ts`): paragraph borders and shading, cell shading and
 * borders inside each cell's box, cell content inset by its border and padding and aligned
 * vertically, clipped to the cell. Coordinates are CSS pixels, y down. DOM-free.
 */
import {
	borderShadowRects,
	cellTextFrameTransform,
	cellVerticalOffset,
	paragraphBorderBands,
	paragraphFrameBounds,
	paragraphShadowRects,
	spacedCellFill,
	spacedFrameFill,
	spacedRowRules,
	type LayoutBlockBox,
	type LayoutBorder,
	type LayoutFragment,
	type LayoutLine,
	type LayoutParagraphBox,
	type LayoutParagraphFrame,
	type LayoutTableBox,
	type LayoutTurnedText,
	type ParagraphShadowRect,
	type SpacedRowFill,
} from '../layout/index';
import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import { overriddenParts } from './pdf-bidi-text';
import { inReadingOrder } from '../layout/mirror-table';
import type { DocxPdfHooks } from './pdf-hooks';
import type { DocxPdfPictures } from './pdf-pictures';
import { paintPageCellBorders, paintPageCellShading } from './pdf-page-cell-border';
import { paintNoteSeparator } from './pdf-note-separator';
import { paintPageParagraphSideBorders } from './pdf-paragraph-side-border';
import { paintShortDashCellBorder } from './pdf-short-dash-border';
import { paintPageTextFrameBorders } from './pdf-text-frame-border';
import { paintPermissionBrackets } from './pdf-permission-brackets';
import { runPositions } from '../inline-marker-positions';
import { cssRgba, fillWith, type DocxPdfText } from './pdf-text';
import { wordPdfColorChannel } from './pdf-css-color';
import { floorWordPdfPx } from './pdf-units';
import { paintNestedCellBorder } from './pdf-nested-cell-border';
import { inWordPdfPagePoints, wordPdfBorderPx, wordPdfPx } from './pdf-units';
import {
	wordFrameTextOriginPx,
	wordPdfBoxOriginPx,
	wordPdfPageBaselinePx,
	wordPdfPageColumnPx,
	wordPdfPageRowPt,
} from './pdf-word-baseline';

export interface DocxPdfPainter {
	page: PdfVectorPage;
	text: DocxPdfText;
	pictures: DocxPdfPictures;
	/** Inline shapes use the floating table's drawing coordinates. */
	inFloatingTable?: true;
	/** The unrounded layout height, for artwork drawn in page coordinates. */
	pageHeightPx?: number;
	/** PDF/A-1 cannot use the transparent masks of patterned borders. */
	opaqueBorders?: boolean;
	/** Tags, links and markup (`pdf-hooks.ts`); absent, blocks are only painted. */
	hooks?: DocxPdfHooks;
	/** The numbered body line's margin mark follows its text in Word's PDF. */
	afterLine?: (line: LayoutLine) => void;
}

const borderWidth = (border: LayoutBorder | undefined) => (border ? border.widthPx : 0);

/** Word uses a gray operator for neutral paragraph shading. */
function setShadingColor(page: PdfVectorPage, color: string, fallback?: string): boolean {
	const rgba = cssRgba(color) ?? cssRgba(fallback);
	if (!rgba || !rgba.a) return false;
	if (rgba.r === rgba.g && rgba.g === rgba.b) page.op(`${Math.round(rgba.r * 1000) / 1000} g`);
	else
		page.withRgbPrecision(3, () =>
			page.fillColor(
				wordPdfColorChannel(rgba.r),
				wordPdfColorChannel(rgba.g),
				wordPdfColorChannel(rgba.b),
			),
		);
	return true;
}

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

/** The fill extends twelve printer columns past the indents, up to the text frame's edges. */
function paintPageParagraphShading(
	page: PdfVectorPage,
	shading: string,
	frame: LayoutParagraphFrame,
	pageHeightPx: number,
	x: number,
	y: number,
	height: number,
	frameWidth?: number,
): void {
	const origin = wordPdfBoxOriginPx(x);
	const outset = (12 * 96) / 600;
	const column = (offset: number) =>
		Math.fround(wordPdfPageColumnPx(origin + wordPdfPx(offset), page.width / 0.75) * 0.75);
	const leftOffset = frame.leftPx - outset;
	const rightOffset = frame.leftPx + frame.widthPx + outset;
	const left = column(frameWidth === undefined ? leftOffset : Math.max(0, leftOffset));
	const right = column(frameWidth === undefined ? rightOffset : Math.min(frameWidth, rightOffset));
	const top = Math.fround(wordPdfPageRowPt(y, pageHeightPx));
	const bottom = Math.fround(wordPdfPageRowPt(y + height, pageHeightPx));
	const native = (value: number) => Number(value.toPrecision(5));
	inWordPdfPagePoints(page, pageHeightPx, () => {
		if (!setShadingColor(page, shading)) return;
		page.rect(native(left), native(bottom), native(right - left), native(top - bottom));
		page.op('f*');
	});
}

/** An isolated horizontal border uses the same outset as an unbordered paragraph fill. */
function paintPageParagraphRule(
	page: PdfVectorPage,
	frame: LayoutParagraphFrame,
	pageHeightPx: number,
	x: number,
	y: number,
	lines: readonly LayoutLine[],
): boolean {
	const borders = frame.borders;
	if (!borders || frame.shading) return false;
	const topBorder = borders.top;
	const border = topBorder ?? borders.bottom;
	if (
		!border ||
		border.style !== 'solid' ||
		border.compound ||
		border.shadow ||
		(topBorder && borders.bottom) ||
		borders.left ||
		borders.right
	)
		return false;
	const line = topBorder ? lines[0] : lines.at(-1);
	if (!line) return false;

	const thickness = wordPdfBorderPx(border.widthPx);
	if (thickness <= 0) return true;
	const start = wordPdfBoxOriginPx(x) + wordPdfPx(frame.leftPx);
	const column = (px: number) => Math.fround(wordPdfPageColumnPx(px, page.width / 0.75) * 0.75);
	const left = column(start);
	const right = column(start + wordPdfPx(frame.widthPx));
	const gap = wordPdfBorderPx(border.spacePx);
	const textEdge = y + line.yPx + (topBorder ? 0 : line.heightPx);
	const lineTop = wordPdfBoxOriginPx(textEdge) + (topBorder ? -gap - thickness : gap);
	const top = wordPdfPageRowPt(lineTop, pageHeightPx);
	const bottom = wordPdfPageRowPt(lineTop + thickness, pageHeightPx);
	const boxHeight = wordPdfPx(pageHeightPx) * 0.75;
	const height = Math.fround(boxHeight - bottom) - Math.fround(boxHeight - top);
	const native = (value: number) => Number(value.toPrecision(5));
	inWordPdfPagePoints(page, pageHeightPx, () => {
		if (!setShadingColor(page, border.color, '#000000')) return;
		page.rect(native(left), native(bottom), native(right - left), native(height));
		page.op('f*');
	});
	return true;
}

export function paintBorderShadows(
	page: PdfVectorPage,
	left: number,
	y: number,
	rects: readonly ParagraphShadowRect[],
): void {
	for (const rect of rects)
		drawBorder(
			page,
			{ widthPx: rect.heightPx, style: 'solid', color: rect.color },
			left + rect.xPx,
			y + rect.yPx,
			rect.widthPx,
			true,
		);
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
	if (frame.shading && setShadingColor(page, frame.shading)) {
		page.rect(left, y, frame.widthPx, height);
		page.op('f');
	}
	if (!frame.borders) return;
	const borders: NonNullable<LayoutParagraphFrame['borders']> = {};
	for (const side of ['top', 'bottom', 'left', 'right'] as const) {
		const border = frame.borders[side];
		if (border) borders[side] = !quantize || border.compound ? border : deviceBorder(border);
	}
	paintBorderShadows(page, left, y, paragraphShadowRects({ ...frame, borders }, height));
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
function paintRunBackgrounds(
	{ page, text, pageHeightPx }: DocxPdfPainter,
	line: LayoutLine,
	x: number,
	y: number,
): void {
	let span:
		| {
				color: string;
				left: number;
				right: number;
				top: number;
				height: number;
				columns: { start: number; end: number } | undefined;
		  }
		| undefined;
	const width = page.width / 0.75;
	const columnsFor =
		!text.origin && pageHeightPx && line.fragments.some((fragment) => fragment.background)
			? text.leaders?.wordLineBackgroundColumns(
					line,
					text.fonts,
					x,
					width,
					pageHeightPx,
					text.compatibility,
				)
			: undefined;
	const flush = () => {
		if (!span || !fillWith(page, span.color, 'transparent')) return;
		const { columns, top, height } = span;
		if (columns && pageHeightPx) {
			const columnPt = (col: number) => wordPdfPageColumnPx((col * 96) / 600, width) * 0.75;
			const left = columnPt(columns.start);
			const right = columnPt(columns.end);
			const bottom = wordPdfPageRowPt(y + top + height, pageHeightPx);
			const high = wordPdfPageRowPt(wordPdfBoxOriginPx(y + top), pageHeightPx);
			const pageHeight = wordPdfPx(pageHeightPx) * 0.75;
			const bandHeight = Math.fround(pageHeight - bottom) - Math.fround(pageHeight - high);
			const native = (value: number) => Number(value.toPrecision(5));
			inWordPdfPagePoints(page, pageHeightPx, () => {
				page.rect(
					native(left),
					native(bottom),
					native(Math.fround(right) - Math.fround(left)),
					native(bandHeight),
				);
				page.op('f*');
			});
			return;
		}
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
		const columns = columnsFor?.(fragment);
		if (
			span &&
			span.color === color &&
			top === span.top &&
			height === span.height &&
			Math.abs(left - span.right) < 1e-6
		) {
			span.columns =
				span.columns && columns && span.columns.end === columns.start
					? { start: span.columns.start, end: columns.end }
					: undefined;
			span.right = right;
		} else {
			flush();
			span = { color, left, right, top, height, columns };
		}
	}
	flush();
}

/** Paints turned text in the cell at `x` and `y`, clipped to it. */
function paintTurnedText(
	painter: DocxPdfPainter,
	{ rotation, boxes }: LayoutTurnedText,
	x: number,
	y: number,
	widthPx: number,
): void {
	const { page, hooks } = painter;
	page.save();
	page.rect(x, y, widthPx, rotation.cellHeightPx);
	page.op('W n');
	const direction = rotation.degrees === 90 ? 1 : -1;
	const tx = x + rotation.xPx;
	const ty = y + rotation.yPx;
	page.concat([0, direction, -direction, 0, tx, ty]);
	const paint = () => {
		for (const paragraph of boxes) paintParagraph(painter, paragraph, 0, 0);
		hooks?.close();
	};
	if (hooks) hooks.withTransform((px, py) => [tx - py * direction, ty + px * direction], paint);
	else paint();
	page.restore();
}

export function paintParagraph(
	painter: DocxPdfPainter,
	box: LayoutParagraphBox,
	originX: number,
	originY: number,
	cellText = false,
	preserveSpaces = false,
	next?: LayoutBlockBox,
): void {
	const { page, text, pictures, hooks } = painter;
	const frameX = originX + (box.xPx ?? 0);
	if (box.turnedText) {
		hooks?.close();
		paintTurnedText(painter, box.turnedText, frameX, originY + box.yPx, box.widthPx ?? 0);
		return;
	}
	const x = box.floating?.pageOffsetX ? wordFrameTextOriginPx(frameX) : frameX;
	const y = originY + box.yPx;
	// Objects floating in table cells (`box.floats`) are on the page's floats, drawn with them.
	if (box.frame) {
		hooks?.decoration();
		const { topPx, heightPx } = paragraphFrameBounds(box.frame, box.heightPx);
		const pageHeight = painter.pageHeightPx;
		const onPage = pageHeight && !text.origin && !cellText;
		if (onPage && box.frame.shading && !box.frame.borders) {
			const nextFrame = next?.kind === 'paragraph' && !next.floating ? next.frame : undefined;
			const extendsToNext =
				!box.floating &&
				nextFrame?.shading &&
				!nextFrame.borders &&
				nextFrame.leftPx === box.frame.leftPx &&
				nextFrame.widthPx === box.frame.widthPx &&
				(next?.xPx ?? 0) === (box.xPx ?? 0);
			const top = y + topPx;
			const bottom =
				extendsToNext && next
					? Math.max(top + heightPx, originY + next.yPx + (nextFrame.topPx ?? 0))
					: top + heightPx;
			const paintTop = top === originY ? wordPdfBoxOriginPx(top) : top;
			paintPageParagraphShading(
				page,
				box.frame.shading,
				box.frame,
				pageHeight,
				frameX,
				paintTop,
				bottom - paintTop,
				box.floating ? box.widthPx : undefined,
			);
		} else if (
			!(
				onPage &&
				!box.floating &&
				paintPageParagraphSideBorders(page, box, pageHeight, frameX, y)
			) &&
			!(
				onPage &&
				box.floating?.pageOffsetX &&
				paintPageTextFrameBorders(page, box, pageHeight, x, y)
			) &&
			!(
				onPage &&
				(!box.floating || (box.floating.pageOffsetX && box.frame.borders?.top)) &&
				paintPageParagraphRule(page, box.frame, pageHeight, frameX, y, box.lines)
			)
		)
			paragraphFrame(page, box.frame, frameX, y + topPx, heightPx);
	}
	hooks?.beginParagraph(box, x, y);
	text.paragraphXPx = x;
	const pageHeight = painter.pageHeightPx;
	const permissionParagraph =
		hooks && pageHeight && !text.origin && !hooks.model.protection?.enforced
			? hooks.paragraphs.get(box.blockId)
			: undefined;
	const permissions = permissionParagraph?.permissions?.filter(
		(range) => !range.fromPrevious || !range.toNext,
	);
	const permissionSourceLength =
		permissions?.length && permissionParagraph
			? (runPositions(permissionParagraph.runs).at(-1) ?? 0)
			: 0;
	for (const line of box.lines) {
		// Word starts a new text object on each line, including indented continuations in cells.
		page.breakTextObject();
		const lineTop = y + line.yPx;
		if (line.emptyMark && !line.trailingBreakMark) {
			const mark = line.emptyMark;
			const markX = x + mark.xPx;
			const fragment = hooks?.fragment(box, mark, markX, lineTop, line) ?? mark;
			text.draw(page, fragment, markX, line, lineTop, 0, 'empty');
		}
		if (pageHeight && permissions?.length)
			paintPermissionBrackets(
				page,
				pageHeight,
				text,
				line,
				x,
				lineTop,
				permissions,
				permissionSourceLength,
				() => hooks?.decoration(),
			);
		if (line.trailingBreakMark) {
			const { font, xPx } = line.trailingBreakMark;
			hooks?.decoration();
			text.drawSpace(
				page,
				{
					text: ' ',
					xPx,
					widthPx: font.sizePx,
					runIndex: 0,
					tab: true,
					fontFamily: font.family,
					fontSizePt: font.sizePx * 0.75,
					...(font.fallback && { fontFallback: font.fallback }),
					...(font.bold && { bold: true }),
					...(font.italic && { italic: true }),
				},
				x + xPx,
				line,
				lineTop,
			);
		}
		if (
			line.fragments.some(
				(fragment) => fragment.background || fragment.textBorder || fragment.underline,
			)
		) {
			hooks?.decoration();
			paintRunBackgrounds(painter, line, x, lineTop);
			paintRunBorders(page, line, x, lineTop);
			text.paintUnderlines(page, line, x, lineTop);
		}
		const overridden =
			!line.pastMargin && line.fragments.some((fragment) => fragment.bidiOverride)
				? overriddenParts(line.fragments, (part) => hooks?.markKey(box, part, line) ?? '')
				: [];
		const paintFragment = (laid: LayoutFragment, index: number) => {
			if (laid.object?.noteSeparator) {
				hooks?.decoration();
				if (!paintNoteSeparator(painter, laid, line, x, lineTop) && fillWith(page, laid.color)) {
					page.rect(x + laid.xPx, lineTop + (laid.topPx ?? 0), laid.object.widthPx, 1);
					page.op('f');
				}
				return;
			}
			if (laid.contentControlTag) {
				hooks?.decoration();
				text.draw(page, laid, x + laid.xPx, line, lineTop);
				return;
			}
			const fragment = hooks ? hooks.fragment(box, laid, x + laid.xPx, lineTop, line) : laid;
			// Inside the marked content of the part's element, which `fragment` opened.
			const opens = overridden.find(({ first }) => first === index);
			if (opens) page.beginActualText(opens.text.replace(/[\t\n\r]/g, ' '));
			if (fragment.object) {
				const left = x + fragment.xPx;
				const top = lineTop + (fragment.topPx ?? 0);
				const { object } = fragment;
				if (object.inlineText) {
					const { hooks: _hooks, ...inlinePainter } = painter;
					const rotation = object.inlineText.rotation;
					if (rotation) {
						page.save();
						page.concat(
							cellTextFrameTransform({
								rotation,
								xPx: left,
								yPx: top,
								widthPx: object.widthPx,
								heightPx: object.heightPx,
							}),
						);
					}
					for (const block of object.inlineText.blocks)
						if (block.kind === 'paragraph')
							paintParagraph(
								inlinePainter,
								block,
								rotation ? 0 : left,
								rotation ? 0 : top,
								false,
								true,
							);
					if (rotation) page.restore();
					text.paragraphXPx = x;
				} else {
					const picture =
						painter.inFloatingTable && object.chart?.shape
							? { ...object, inFloatingTable: true as const }
							: object;
					pictures.draw(page, picture, left, top, {
						centered: !!line.centerAlignEdgesPx && line.fragments.length === 1,
						pageHeightPx: text.origin ? undefined : painter.pageHeightPx,
					});
				}
				return;
			}
			// A tab without a leader still separates its neighbours in selectable text.
			// The first space is emitted with the previous word; keep later authored spaces too.
			if (
				(fragment.tab && !fragment.leader) ||
				(fragment.text === ' ' && line.fragments[index - 1]?.text === ' ') ||
				(preserveSpaces && !!fragment.text && !fragment.text.trim())
			) {
				text.drawSpace(
					page,
					preserveSpaces ? { ...fragment, tab: true } : fragment,
					x + fragment.xPx,
					line,
					lineTop,
				);
				return;
			}
			const next = line.fragments[index + 1];
			const { listTab, ...laidText } = fragment;
			const writableTab = Boolean(listTab && next?.text.trim() && text.canWriteText(next));
			if (!fragment.text && !fragment.leader && !writableTab && !fragment.background) return;
			// A space fragment after a word is written with the word as its trailing space, stretched to
			// the space's laid-out width (justified lines widen it); its own fragment then draws only
			// its highlight and lines.
			const spaced =
				!preserveSpaces &&
				!!fragment.text.trim() &&
				!!next?.text &&
				next.text !== '\u3000' &&
				!next.object &&
				!next.text.trim();
			const gap = spaced
				? Math.max(0, next.xPx + next.widthPx - fragment.xPx - fragment.widthPx)
				: 0;
			const { background, underline, ...ink } = laidText;
			text.draw(
				page,
				{
					...ink,
					...(writableTab ? { listTab: true } : {}),
					...(background && background !== laid.background ? { background } : {}),
					...(underline && !laid.underline ? { underline } : {}),
				},
				x + fragment.xPx,
				line,
				lineTop,
				gap,
				!!next?.text.trim() && !next.object,
			);
		};
		for (const [index, fragment] of line.fragments.entries()) {
			paintFragment(fragment, index);
			if (overridden.some(({ last }) => last === index)) page.endMarked();
		}
		if (line.endMark) {
			const markX = x + line.endMark.xPx;
			const mark = hooks?.fragment(box, line.endMark, markX, lineTop, line) ?? line.endMark;
			text.draw(page, mark, markX, line, lineTop, 0, 'end');
		}
		if (cellText && !line.endMark && line === box.lines.at(-1)) {
			// Word writes the table paragraph mark as a space at the end of its last line.
			for (let index = line.fragments.length - 1; index >= 0; index--) {
				const end = line.fragments[index]!;
				if (!end.text && !end.object) continue;
				if (end.text.trim() && !/\s$/.test(end.text))
					text.drawSpace(page, { ...end, tab: true }, x + end.xPx + end.widthPx, line, lineTop);
				break;
			}
		}
		painter.afterLine?.(line);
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

function paintRowShading(
	painter: DocxPdfPainter,
	box: LayoutTableBox,
	rowIndex: number,
	columnX: number,
	tableX: number,
	tableY: number,
	withText: boolean,
): void {
	const { page, hooks, pageHeightPx } = painter;
	const alignedFrame = box.floating?.alignH !== undefined;
	const pageCoordinates = !painter.text.origin && (alignedFrame || (!box.floating && withText));
	const row = box.rows[rowIndex]!;
	let started = false;
	row.cells.forEach((paragraphs, cellIndex) => {
		const geometry = cellGeometry(box, row, cellIndex);
		if (geometry.box || !geometry.shading || !setShadingColor(page, geometry.shading)) return;
		const spanEnd = Math.min(box.rows.length, rowIndex + (geometry.mergeRows ?? 1));
		const spanLast = box.rows[spanEnd - 1]!;
		if (!started) hooks?.decoration();
		started = true;
		if (
			pageCoordinates &&
			pageHeightPx &&
			paintPageCellShading(page, pageHeightPx, geometry, {
				columnX: alignedFrame ? tableX : columnX,
				tableX,
				...(alignedFrame ? { tableTop: tableY } : {}),
				rowY: tableY + row.yPx,
				rowHeight: row.heightPx,
				...(spanEnd > rowIndex + 1
					? {
							span: {
								heightPx: spanLast.yPx + spanLast.heightPx - row.yPx,
								lastRow: spanEnd === box.rows.length,
							},
						}
					: {}),
				paragraphs,
				firstCell: cellIndex === 0,
				lastCell: cellIndex === row.cells.length - 1,
				lastRow: rowIndex === box.rows.length - 1,
			})
		)
			return;
		page.rect(tableX + geometry.xPx, tableY + row.yPx, geometry.widthPx, row.heightPx);
		page.op('f');
	});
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

/**
 * Word centres a vertical cell border a quarter point right of its gridline, so a thick one
 * reaches into the cell on its left (measured, `table-word-layout` v01-v03, s07 and s23).
 */
const BORDER_CENTRE_PX = 0.32;

function drawTableVerticalBorder(
	painter: DocxPdfPainter,
	line: LayoutBorder | undefined,
	x: number,
	y: number,
	height: number,
	pageHeightPx: number | undefined,
): void {
	if (!line) return;
	const { page } = painter;
	if (pageHeightPx && line.style === 'solid' && !line.compound) {
		const top = wordPdfPageBaselinePx(y, pageHeightPx);
		const bottom = wordPdfPageBaselinePx(y + height, pageHeightPx);
		// Word emits isolated solid rules as rectangles in PDF points. The page transform's
		// floating-point error otherwise changes the antialiasing at their endpoints.
		page.save();
		page.concat([4 / 3, 0, 0, -4 / 3, 0, pageHeightPx]);
		drawBorder(
			page,
			{ ...line, widthPx: line.widthPx * 0.75 },
			wordPdfPageColumnPx(x, page.width / 0.75) * 0.75,
			(pageHeightPx - bottom) * 0.75,
			(bottom - top) * 0.75,
			false,
		);
		page.restore();
	} else drawTableBorder(page, line, x, y, height, false);
}

/** Shading of a table with cell spacing: the table's own behind every row, then the cells'. */
function paintSpacedShading(
	{ page, hooks }: DocxPdfPainter,
	box: LayoutTableBox,
	tableX: number,
	tableY: number,
): void {
	const fill = (y: number, { xPx, yPx, widthPx, heightPx, color }: SpacedRowFill) => {
		if (!setShadingColor(page, color)) return;
		page.rect(tableX + xPx, y + yPx, widthPx, heightPx);
		page.op('f');
	};
	hooks?.decoration();
	for (const row of box.rows) for (const f of spacedFrameFill(row)) fill(tableY + row.yPx, f);
	for (const row of box.rows)
		for (const cell of row.geometry ?? [])
			for (const f of spacedCellFill(cell)) fill(tableY + row.yPx, f);
	hooks?.close();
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
	const left = originX + (box.xPx ?? 0);
	const frameIndent = box.floating?.paragraphFrameIndentPx;
	// Snap the paragraph frame's anchor before applying the table's inset.
	const snapFrame =
		box.floating?.autoParagraphFrameX && box.floating.leftPx > 0 ? wordPdfPx : wordPdfBorderPx;
	const tableX =
		frameIndent !== undefined && painter.pageHeightPx && !painter.text.origin
			? snapFrame(left - frameIndent) + frameIndent
			: left;
	const tableY = originY + box.yPx;
	const borderGridHeight = box.rows.every((row) =>
		row.geometry?.every(({ borders }) => !borders?.top && !borders?.bottom),
	)
		? painter.pageHeightPx
		: undefined;
	hooks?.beginTable(box.blockId, withText, tableX, tableY, box.heightPx);
	if (box.rows.some((row) => row.frame)) paintSpacedShading(painter, box, tableX, tableY);
	const shadeRow = (rowIndex: number) =>
		paintRowShading(painter, box, rowIndex, originX, tableX, tableY, withText);
	const shadeInRowOrder =
		withText &&
		!box.floating &&
		!painter.text.origin &&
		box.rows.every((row) =>
			row.geometry?.every((cell) => cell.borderInsetsReserved && (cell.mergeRows ?? 1) === 1),
		);
	// Merged text can cross into later rows, so paint all their backgrounds before painting text.
	if (!shadeInRowOrder) box.rows.forEach((_, index) => shadeRow(index));
	box.rows.forEach((row, rowIndex) => {
		if (shadeInRowOrder) shadeRow(rowIndex);
		const rowY = tableY + row.yPx;
		const lastRow = rowIndex === box.rows.length - 1;
		const topMargin =
			row.geometry?.reduce((max, cell) => Math.max(max, cell.borderTopMarginPx ?? 0), 0) ?? 0;
		hooks?.beginRow(row, rowIndex, rowY);
		if (row.frame) {
			hooks?.decoration();
			for (const { border, xPx, yPx, lengthPx, horizontal } of spacedRowRules(row))
				drawTableBorder(
					page,
					border.compound ? border : deviceBorder(border),
					tableX + xPx,
					rowY + yPx,
					lengthPx,
					horizontal,
				);
			hooks?.close();
		}
		// Read (and tagged) from the first cell of the file, wherever that lies.
		const cells = inReadingOrder([...row.cells.entries()], box.mirrored);
		cells.forEach(([cellIndex, paragraphs], order) => {
			hooks?.beginCell(order, tableX, rowY, row.heightPx);
			hooks?.decoration();
			const geometry = cellGeometry(box, row, cellIndex);
			const x = tableX + geometry.xPx;
			const width = geometry.widthPx;
			const height = row.heightPx;
			const { borders, box: spaced } = geometry;
			if (borders?.right?.shadow || borders?.bottom?.shadow)
				paintBorderShadows(page, x, rowY, borderShadowRects(borders, width, height));
			const lastCell = cellIndex === row.cells.length - 1;
			const pageHeight = painter.pageHeightPx;
			const pageCoordinates = pageHeight && withText && !painter.text.origin;
			const alignedFrame = box.floating?.alignH !== undefined;
			const pageBorders =
				!geometry.box &&
				pageCoordinates &&
				paintPageCellBorders(
					page,
					pageHeight,
					alignedFrame ? tableX : originX,
					tableX,
					rowY,
					height,
					geometry,
					topMargin,
					{
						firstCell: cellIndex === 0,
						lastCell,
						firstRow: rowIndex === 0,
						lastRow,
						...(box.floating?.positionedByOffset && { positionedByOffset: true }),
						...(alignedFrame ? { tableTop: tableY } : {}),
					},
				);
			const nestedBorder =
				!geometry.box &&
				!withText &&
				pageHeight &&
				!painter.text.origin &&
				box.rows.length === 1 &&
				row.cells.length === 1 &&
				geometry.borderInsetsReserved &&
				paintNestedCellBorder(page, pageHeight, x, rowY, width, height, borders);
			if (!pageBorders && !nestedBorder && !geometry.box) {
				const resolve = (b: LayoutBorder | undefined) =>
					b ? (b.compound ? b : deviceBorder(b)) : undefined;
				const top = resolve(borders?.top);
				const bottom = resolve(borders?.bottom);
				const left = resolve(borders?.left);
				const right = resolve(borders?.right);
				const cell = { columnX: originX, x, y: rowY, width, height };
				const patternRight = geometry.patternRightOffsetPx ?? 0;
				if (
					!pageCoordinates ||
					box.floating ||
					painter.opaqueBorders ||
					!paintShortDashCellBorder(
						page,
						pageHeight,
						'top',
						borders?.top,
						lastCell ? borders?.right : undefined,
						cell,
					)
				)
					drawTableBorder(page, top, x, rowY, width, true);
				drawTableVerticalBorder(
					painter,
					left,
					x + (geometry.patternLeftOffsetPx ?? 0) + BORDER_CENTRE_PX - borderWidth(left) / 2,
					rowY,
					height,
					borderGridHeight,
				);
				if (
					lastCell &&
					(!pageCoordinates ||
						box.floating ||
						painter.opaqueBorders ||
						!paintShortDashCellBorder(page, pageHeight, 'right', borders?.right, borders?.top, {
							...cell,
							width: width + patternRight,
						}))
				)
					drawTableVerticalBorder(
						painter,
						right,
						x + width + patternRight + BORDER_CENTRE_PX - borderWidth(right) / 2,
						rowY,
						height,
						borderGridHeight,
					);
				// A row reserves a double rule's nominal width below its text but draws the bands
				// from where they started before (2228), so the rule starts that room up.
				const bottomRoom =
					geometry.borderInsetsReserved && bottom?.reservePx !== undefined
						? bottom.reservePx
						: borderWidth(bottom);
				if (lastRow) drawTableBorder(page, bottom, x, rowY + height - bottomRoom, width, true);
			}
			const offset = cellVerticalOffset(geometry, row.heightPx);
			const reserved = geometry.borderInsetsReserved;
			const contentX = x + (reserved ? 0 : borderWidth(borders?.left)) + geometry.paddingLeftPx;
			const contentY = rowY + offset;
			for (const nested of row.cellTables?.[cellIndex] ?? [])
				paintTable(painter, nested, x + geometry.paddingLeftPx, rowY + offset, false);
			if (withText && paragraphs.length) {
				// A vertical merge shows its text below its first row; other cells clip to their box.
				const rotation = geometry.textFrame ? undefined : geometry.textRotation;
				const frame = geometry.textFrame;
				const clip = frame || !(geometry.mergeRows && geometry.mergeRows > 1);
				hooks?.close();
				if (rotation) {
					paintTurnedText(painter, { rotation, boxes: paragraphs }, x, rowY, width);
				} else {
					if (clip) {
						page.save();
						if (frame) page.rect(x + frame.xPx, rowY + frame.yPx, frame.widthPx, frame.heightPx);
						else page.rect(x, rowY + (spaced?.topPx ?? 0), width, spaced?.heightPx ?? height);
						page.op('W n');
					}
					if (frame) {
						const paint = () => {
							for (const paragraph of paragraphs) paintParagraph(painter, paragraph, 0, 0);
						};
						const matrix = cellTextFrameTransform(frame);
						const [a, b, c, d, e, f] = matrix;
						page.concat([1, 0, 0, 1, x, rowY]);
						page.concat(matrix);
						const previousOrigin = painter.text.origin;
						painter.text.origin = [frame.rotation, x + frame.xPx, rowY + frame.yPx, frame.heightPx];
						if (hooks)
							hooks.withTransform(
								(px, py) => [x + a * px + c * py + e, rowY + b * px + d * py + f],
								paint,
							);
						else paint();
						painter.text.origin = previousOrigin;
					} else {
						const inset = contentX - originX;
						// A whole-column inset keeps the device column of the containing text track.
						const textX =
							pageHeight &&
							!box.floating &&
							!painter.text.origin &&
							Math.abs(inset - wordPdfPx(inset)) < 1e-6
								? wordPdfBoxOriginPx(originX) + inset
								: contentX;
						for (const paragraph of paragraphs)
							paintParagraph(cellPainter, paragraph, textX, contentY, true);
					}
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
	next?: LayoutBlockBox,
): void {
	if (box.kind === 'paragraph') paintParagraph(painter, box, originX, originY, false, false, next);
	else paintTable(painter, box, originX, originY);
}
