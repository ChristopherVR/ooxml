import type { LayoutColumns, LayoutFloat, LayoutPageGeometry, LayoutParagraph } from './input';
import type { LayoutColumnBox, LayoutFloatBox, LayoutLine, LayoutPageBox } from './result';
import { pxToTwips, twipsToPx } from './units';
import { floatExclusion, wrapSideWidths, wrapsText } from './wrap';
import { drawingSizePage, sizeRelativeFloat } from './float-relative-size';
import { holdOnPage, quarterTurned } from './turned-frame';

export const FLOAT_WRAP_NOTE =
	'Tight and Through wrapping use the outside edges of the saved outline on each line. Gaps inside the outline and wrapping around several pictures on the same line may differ from Word.';

/** What placing a float needs: its size and its horizontal and vertical frame. */
export type FloatFrame = Pick<
	LayoutFloat,
	| 'widthPx'
	| 'heightPx'
	| 'relativeFromH'
	| 'alignH'
	| 'offsetXPx'
	| 'relativeFromV'
	| 'alignV'
	| 'offsetYPx'
	| 'offsetXPercent'
	| 'offsetYPercent'
	| 'relativeSize'
	| 'paintAtSize'
	| 'effectExtentPx'
	| 'alignToTwips'
	| 'offsetFromEffectBounds'
>;

export interface Span {
	start: number;
	size: number;
}

/**
 * The areas a float's `wp:positionH`/`wp:positionV` frames name, in one coordinate space: the page
 * for a body paragraph, the cell for an object laid out in a table cell (`cell-floats.ts`).
 */
export interface FloatFrames {
	evenPage?: boolean;
	/** Facing-page anchors use the right side as the inside edge on even pages. */
	insideOnRight?: true;
	page: Span;
	margin: Span;
	leftMargin: Span;
	rightMargin: Span;
	column: Span;
	/** Where the character before the anchor starts (`character`); the column's start otherwise. */
	characterPx?: number;
	pageV: Span;
	marginV: Span;
	topMargin: Span;
	bottomMargin: Span;
	paragraph: Span;
	/** The anchor's line (`line`); the paragraph otherwise. */
	line?: Span;
}

function horizontalSpan(from: FloatFrame['relativeFromH'], frames: FloatFrames): Span {
	switch (from) {
		case 'page':
			return frames.page;
		case 'margin':
			return frames.margin;
		case 'leftMargin':
			return frames.leftMargin;
		case 'rightMargin':
			return frames.rightMargin;
		case 'insideMargin':
			return frames.insideOnRight ? frames.rightMargin : frames.leftMargin;
		case 'outsideMargin':
			return frames.insideOnRight ? frames.leftMargin : frames.rightMargin;
		case 'character':
			return frames.characterPx === undefined
				? frames.column
				: { start: frames.characterPx, size: 0 };
		default:
			// `column`, Word's default.
			return frames.column;
	}
}

type VerticalFrames = Pick<
	FloatFrames,
	'pageV' | 'marginV' | 'topMargin' | 'bottomMargin' | 'paragraph' | 'line'
>;
type VerticalPage = Pick<LayoutPageBox, 'heightPx' | 'marginTopPx' | 'marginBottomPx'>;

function verticalSpan(from: FloatFrame['relativeFromV'], frames: VerticalFrames): Span {
	switch (from) {
		case 'page':
			return frames.pageV;
		case 'margin':
			return frames.marginV;
		case 'topMargin':
		case 'insideMargin':
			return frames.topMargin;
		case 'bottomMargin':
		case 'outsideMargin':
			return frames.bottomMargin;
		case 'line':
			return frames.line ?? frames.paragraph;
		default:
			// `paragraph`, Word's default.
			return frames.paragraph;
	}
}

/**
 * Whether a floating object is vertically positioned relative to its paragraph (or line),
 * rather than the page or margins.
 */
export function isParagraphAnchoredV(float: Pick<FloatFrame, 'relativeFromV'>): boolean {
	const rel = float.relativeFromV;
	return rel === undefined || rel === 'paragraph' || rel === 'line';
}

/** A top-and-bottom object starting with its paragraph can reserve room as the paragraph flows. */
export function paragraphStartWraps(
	paragraph: LayoutParagraph,
	columns: LayoutColumns | undefined,
	page?: Pick<LayoutPageGeometry, 'widthPx' | 'marginLeftPx' | 'marginRightPx'>,
): LayoutFloat[] | undefined {
	// An object reaching another column, or an out-of-flow frame, still needs page-wide wrapping.
	if (!paragraph.floats?.length || paragraph.textFrame || (columns?.count ?? 1) > 1) return;
	const columnWidthPx =
		page &&
		(columns?.widths?.[0]?.widthPx ?? page.widthPx - page.marginLeftPx - page.marginRightPx);
	const floats = paragraph.floats.filter(
		(float) =>
			(float.sourceOffset ?? 0) === 0 &&
			(!float.relativeFromV || float.relativeFromV === 'paragraph') &&
			float.relativeFromH !== 'character' &&
			!float.textBox &&
			((float.wrap === 'topAndBottom' &&
				(float.alignV === 'top' || (!float.alignV && !float.offsetYPx && !float.offsetYPercent))) ||
				fillsColumnFromTop(float, columnWidthPx)),
	);
	return floats.length ? floats : undefined;
}

/**
 * A square, tight or through object starting at (or just above) its paragraph's top that leaves
 * no room for text on either side of the column: like a top-and-bottom one, its paragraph's text
 * starts below it (2465: a 471 pt wide wrapTight chart 0.15 pt above its paragraph in a 453.6 pt
 * column; Word puts the paragraph's first line under it).
 */
function fillsColumnFromTop(float: LayoutFloat, columnWidthPx: number | undefined): boolean {
	if (columnWidthPx === undefined) return false;
	if (float.wrap !== 'square' && float.wrap !== 'tight' && float.wrap !== 'through') return false;
	if (float.alignV || float.offsetYPercent || (float.offsetYPx ?? 0) > 0) return false;
	if (float.alignH || float.offsetXPercent) return false;
	if (float.relativeFromH && float.relativeFromH !== 'column' && float.relativeFromH !== 'margin')
		return false;
	const authored = float.wrap === 'square' ? undefined : float.wrapPolygon;
	const sideLeft = authored?.leftPx ?? float.wrapSidesPx?.left ?? 0;
	const sideRight = authored?.rightPx ?? float.wrapSidesPx?.right ?? 0;
	const left = (float.offsetXPx ?? 0) - sideLeft;
	const right = (float.offsetXPx ?? 0) + (float.widthPx ?? 0) + sideRight;
	const room = wrapSideWidths(float.wrapText, left, right, columnWidthPx);
	return room.left < MIN_TEXT_SIDE_PX && room.right < MIN_TEXT_SIDE_PX;
}

/** Narrowest room Word sets text in beside a wrapped object (wrap.ts uses the same 36 pt). */
const MIN_TEXT_SIDE_PX = 48;

function verticalPageFrames(page: VerticalPage) {
	return {
		pageV: { start: 0, size: page.heightPx },
		marginV: {
			start: page.marginTopPx,
			size: page.heightPx - page.marginTopPx - page.marginBottomPx,
		},
		topMargin: { start: 0, size: page.marginTopPx },
		bottomMargin: { start: page.heightPx - page.marginBottomPx, size: page.marginBottomPx },
	};
}

/**
 * The frames of a body paragraph's float: the page, its margins, the column and the paragraph;
 * `anchor` (from {@link anchorPoint}) is relative to the paragraph's box.
 */
export function pageFrames(
	page: LayoutPageBox,
	column: Pick<LayoutColumnBox, 'xPx' | 'widthPx'>,
	paragraph: { topPx: number; heightPx: number; spaceBeforePx?: number },
	anchor?: { line: Span; characterPx: number },
	pageNumber?: number,
): FloatFrames {
	const left = page.marginLeftPx;
	return {
		evenPage: (pageNumber ?? page.index + 1) % 2 === 0,
		...((pageNumber ?? page.index + 1) % 2 === 0 ? { insideOnRight: true } : {}),
		page: { start: 0, size: page.widthPx },
		margin: { start: left, size: page.widthPx - left - page.marginRightPx },
		leftMargin: { start: 0, size: left },
		rightMargin: { start: page.widthPx - page.marginRightPx, size: page.marginRightPx },
		column: { start: left + column.xPx, size: column.widthPx },
		...verticalPageFrames(page),
		paragraph: {
			start: paragraph.topPx - (paragraph.spaceBeforePx ?? 0),
			size: paragraph.heightPx + (paragraph.spaceBeforePx ?? 0),
		},
		...(anchor
			? {
					line: { start: paragraph.topPx + anchor.line.start, size: anchor.line.size },
					characterPx: left + column.xPx + anchor.characterPx,
				}
			: {}),
	};
}

function relativeWidthFrom(from: string, evenPage: boolean | undefined): string {
	if (from === 'insideMargin') return evenPage ? 'rightMargin' : 'leftMargin';
	if (from === 'outsideMargin') return evenPage ? 'leftMargin' : 'rightMargin';
	return from;
}

function resolvedExtent(base: number, area: Span, fraction: number): number {
	const extent = area.size * fraction;
	return Number.isFinite(extent) && extent > 0 ? extent : base;
}

function place(
	area: Span,
	size: number,
	align: string | undefined,
	offset: number | undefined,
	percent?: number,
	before = 0,
	after = 0,
): number {
	if (align === 'center') return area.start + (area.size - size - before - after) / 2 + before;
	if (align === 'right' || align === 'bottom' || align === 'outside')
		return area.start + area.size - size - after;
	if (align) return area.start + before;
	if (percent !== undefined) return area.start + (area.size * percent) / 100;
	return area.start + (offset ?? 0);
}

type VerticalFloat = Pick<
	FloatFrame,
	| 'relativeFromV'
	| 'heightPx'
	| 'alignV'
	| 'offsetYPx'
	| 'offsetYPercent'
	| 'effectExtentPx'
	| 'offsetFromEffectBounds'
	| 'alignToTwips'
>;

function verticalPosition(float: VerticalFloat, area: Span, heightPx: number): number {
	const effect = float.effectExtentPx;
	const y =
		place(
			area,
			heightPx,
			float.alignV,
			float.offsetYPx,
			float.offsetYPercent,
			effect?.top,
			effect?.bottom,
		) + (!float.alignV && float.offsetFromEffectBounds ? (effect?.top ?? 0) : 0);
	return float.alignToTwips && float.alignV ? twipsToPx(pxToTwips(y)) : y;
}

/** Vertical placement for a flowed view supplying its own paragraph and line measurements. */
export function floatTopOnPage(
	float: VerticalFloat,
	page: VerticalPage,
	paragraph: Span,
	line?: Span,
): number {
	const frames = { ...verticalPageFrames(page), paragraph, ...(line ? { line } : {}) };
	return verticalPosition(float, verticalSpan(float.relativeFromV, frames), float.heightPx);
}

/** A float's top-left and the origin its offsets are measured from, in its frames' space. */
export function placeInFrames(float: FloatFrame, frames: FloatFrames, sizing = frames) {
	const h = horizontalSpan(float.relativeFromH, frames);
	const v = verticalSpan(float.relativeFromV, frames);
	const width = float.relativeSize?.width;
	const height = float.relativeSize?.height;
	const relativeWidthPx = width
		? resolvedExtent(
				float.widthPx,
				horizontalSpan(relativeWidthFrom(width.from, sizing.evenPage), sizing),
				width.fraction,
			)
		: float.widthPx;
	// Word uses the bottom margin on odd pages and the top on even pages for both vertical sides.
	const heightFrom =
		height?.from === 'insideMargin' || height?.from === 'outsideMargin'
			? sizing.evenPage
				? 'topMargin'
				: 'bottomMargin'
			: height?.from;
	const relativeHeightPx = height
		? resolvedExtent(float.heightPx, verticalSpan(heightFrom, sizing), height.fraction)
		: float.heightPx;
	const paint =
		relativeWidthPx !== float.widthPx || relativeHeightPx !== float.heightPx
			? float.paintAtSize?.(relativeWidthPx, relativeHeightPx)
			: undefined;
	const widthPx = paint?.widthPx ?? relativeWidthPx;
	const heightPx = paint?.heightPx ?? relativeHeightPx;
	const horizontalAlignment =
		float.alignH === 'inside'
			? frames.insideOnRight
				? 'right'
				: 'left'
			: float.alignH === 'outside'
				? frames.insideOnRight
					? 'left'
					: 'right'
				: float.alignH;
	const effect = float.effectExtentPx;
	const x =
		place(
			h,
			widthPx,
			horizontalAlignment,
			float.offsetXPx,
			float.offsetXPercent,
			effect?.left,
			effect?.right,
		) + (!horizontalAlignment && float.offsetFromEffectBounds ? (effect?.left ?? 0) : 0);
	return {
		xPx: float.alignToTwips && horizontalAlignment ? twipsToPx(pxToTwips(x)) : x,
		yPx: verticalPosition(float, v, heightPx),
		originXPx: h.start,
		originYPx: v.start,
		widthPx,
		heightPx,
		...(paint ? { paint } : {}),
	};
}

/** Places a float in the paper's coordinate space, including Word's oversize picture placement. */
export function placeInPageFrames(
	float: LayoutFloat,
	frames: FloatFrames,
): ReturnType<typeof placeInFrames> {
	const position = placeInFrames(float, frames);
	if (
		position.widthPx > frames.page.size &&
		position.xPx > frames.page.start &&
		(float.relativeFromH ?? 'column') === 'column' &&
		float.contentType.startsWith('image/') &&
		!float.behindText &&
		wrapsText(float)
	) {
		// Word starts an overwide wrapping picture at the paper edge and clips its right side.
		position.xPx = frames.page.start;
	}
	return position;
}

/** Text runs beside the object: square, tight or through wrapping. */
const wrapsBeside = ({ wrap }: Pick<LayoutFloat, 'wrap'>): boolean =>
	wrap === 'square' || wrap === 'tight' || wrap === 'through';

export type FloatPlacement = ReturnType<typeof placeInFrames> & { bottomClamped?: true };

/** Word can reduce a top-and-bottom float's offset when the object still fits below its anchor. */
export function placeBodyFloat(
	float: LayoutFloat,
	frames: FloatFrames,
	keepWrappingFloatsAboveBottomMargin: boolean,
): FloatPlacement {
	const position = holdOnPage(
		float,
		placeInPageFrames(float, frames),
		frames,
		keepWrappingFloatsAboveBottomMargin,
	);
	const pageBottom = frames.pageV.start + frames.pageV.size;
	// Before compatibility mode 15 Word moves an object that text wraps beside up to the paper's
	// bottom edge, however far it passes it, and its anchor stays on the page (Word 16.0.20625:
	// 240 pictures and text boxes 5 to 120 pt past the edge, modes 12 and 14 and none; #354).
	const legacySquarePaperClamp =
		!keepWrappingFloatsAboveBottomMargin &&
		wrapsBeside(float) &&
		(float.relativeFromV === undefined || float.relativeFromV === 'paragraph') &&
		!float.behindText &&
		float.textBox?.autofit !== 'shape' &&
		position.yPx + position.heightPx > pageBottom;
	const bottomClamped =
		legacySquarePaperClamp ||
		(float.relativeFromV === 'page' &&
			float.wrap === 'topAndBottom' &&
			float.contentType.startsWith('image/') &&
			!float.behindText &&
			position.heightPx <= frames.pageV.size &&
			position.yPx + position.heightPx > pageBottom);
	if (bottomClamped) position.yPx = Math.max(frames.pageV.start, pageBottom - position.heightPx);
	const limit = frames.bottomMargin.start - position.heightPx;
	if (
		keepWrappingFloatsAboveBottomMargin &&
		float.wrap === 'topAndBottom' &&
		isParagraphAnchoredV(float) &&
		position.originYPx <= limit
	)
		position.yPx = Math.min(position.yPx, limit);
	return bottomClamped ? { ...position, bottomClamped: true } : position;
}

/**
 * A floating picture's top-left on the page (CSS pixels), from its horizontal and vertical frame,
 * alignment and offset. `paragraph` is the anchor paragraph's page-relative top and height.
 */
export function floatPosition(
	float: FloatFrame,
	page: LayoutPageBox,
	column: Pick<LayoutColumnBox, 'xPx' | 'widthPx'>,
	paragraph: { topPx: number; heightPx: number },
): { xPx: number; yPx: number } {
	const { xPx, yPx } = placeInFrames(float, pageFrames(page, column, paragraph));
	return { xPx, yPx };
}

/** Where a float's `posOffset` is measured from: the start of its horizontal and vertical frame. */
export function floatOrigin(
	float: LayoutFloat,
	page: LayoutPageBox,
	column: Pick<LayoutColumnBox, 'xPx' | 'widthPx'>,
	paragraph: { topPx: number; heightPx: number },
): { xPx: number; yPx: number } {
	const { originXPx, originYPx } = placeInFrames(float, pageFrames(page, column, paragraph));
	return { xPx: originXPx, yPx: originYPx };
}

/** Word's modern layout moves crowded mixed-layer anchors with their autofitted text boxes. */
export function hasCrowdedFloatAnchor(floats: readonly LayoutFloat[], textWidth: number): boolean {
	return (
		floats.length >= 4 &&
		floats.some((float) => float.behindText) &&
		floats.reduce(
			(width, float) =>
				width + (wrapsText(float) ? floatExclusion({ ...float, xPx: 0, yPx: 0 }).widthPx : 0),
			0,
		) >= textWidth
	);
}

/**
 * Only a wrapping float positioned from its paragraph or line can force its anchor to the
 * next page. Legacy modes allow the bottom margin, and `placeBodyFloat` holds an object with text
 * beside it on the paper instead of moving its anchor (#354).
 */
export function floatExceedsBottomLimit(
	page: LayoutPageBox,
	column: Pick<LayoutColumnBox, 'xPx' | 'widthPx'>,
	paragraph: { topPx: number; heightPx: number; spaceBeforePx?: number },
	lines: readonly LayoutLine[],
	authored: LayoutFloat,
	keepWrappingFloatsAboveBottomMargin = false,
	crowdedAnchor = false,
	preWrapLines?: readonly LayoutLine[],
): boolean {
	if (!wrapsText(authored) || !isParagraphAnchoredV(authored)) return false;
	const float = sizeRelativeFloat(authored, drawingSizePage(page, page.index + 1));
	const containsTable = float.textBoxLayout?.blocks.some((block) => block.kind === 'table');
	const anchor = anchorPointForFloat(float, lines, preWrapLines);
	const frames = pageFrames(page, column, paragraph, anchor);
	const placement = placeBodyFloat(float, frames, keepWrappingFloatsAboveBottomMargin);
	if (placement.bottomClamped && wrapsBeside(float)) return false;
	const { yPx, heightPx } = placement;
	const autoFit = float.textBox?.autofit === 'shape';
	const usesBottomMargin =
		keepWrappingFloatsAboveBottomMargin && (!autoFit || crowdedAnchor || containsTable);
	const limit = usesBottomMargin ? page.heightPx - page.marginBottomPx : page.heightPx;
	if (autoFit) {
		// Ordinary autofitted text boxes can use the bottom margin. Move the anchor when the box
		// passes its limit on this page and fits on a fresh one. Word 2013 layout moves a box too
		// tall for any page as well, once, while older modes keep it and shift it up (Word
		// 16.0.20625, boxes of 40 to 120 lines after 0 and 5 paragraphs, modes 14 and 15).
		const fresh = pageFrames(
			page,
			column,
			{ topPx: page.marginTopPx, heightPx: paragraph.heightPx },
			anchor,
		);
		const placed = placeInFrames(float, fresh);
		const gainsRoom = keepWrappingFloatsAboveBottomMargin && placed.yPx < yPx - 1e-6;
		if (!gainsRoom && placed.yPx + placed.heightPx > limit) return false;
	}
	// Positioned well below its paragraph, the object moves up to end at the bottom margin instead
	// (float-bottom-margin.ts, which also places it with its siblings).
	if (keepWrappingFloatsAboveBottomMargin && !autoFit) {
		const margin = page.heightPx - page.marginBottomPx;
		if (margin - heightPx >= paragraph.topPx + paragraph.heightPx - 1e-6) return false;
	}
	return yPx + heightPx > limit;
}

/**
 * Whether `float` is a square-wrapped object positioned vertically from its anchor line.
 * Word places such objects from the line before the paragraph wraps around them (#354).
 */
export function isSquareLineFloat(float: Pick<LayoutFloat, 'wrap' | 'relativeFromV'>): boolean {
	return float.wrap === 'square' && float.relativeFromV === 'line';
}

/**
 * Anchor line and character offset for `float`, using `preWrapLines` for the line frame of a
 * square-wrapped line-relative object (#354).
 */
export function anchorPointForFloat(
	float: Pick<LayoutFloat, 'wrap' | 'relativeFromV' | 'sourceOffset'>,
	lines: readonly LayoutLine[],
	preWrapLines?: readonly LayoutLine[],
): { line: Span; characterPx: number } | undefined {
	const anchor = anchorPoint(lines, float.sourceOffset);
	if (!preWrapLines || !isSquareLineFloat(float)) return anchor;
	const preWrap = anchorPoint(preWrapLines, float.sourceOffset);
	if (!preWrap) return anchor;
	return anchor ? { ...anchor, line: preWrap.line } : preWrap;
}

/**
 * The anchor's line (relative to its paragraph box's top) and where the character before it starts
 * (relative to the box's left): Word measures a `character` frame from that character's left edge.
 */
export function anchorPoint(
	lines: readonly LayoutLine[],
	sourceOffset: number | undefined,
): { line: Span; characterPx: number } | undefined {
	if (sourceOffset === undefined || !lines.length) return undefined;
	const line =
		lines.find((item) => sourceOffset >= item.sourceStart && sourceOffset < item.sourceEnd) ??
		[...lines].reverse().find((item) => item.sourceStart <= sourceOffset) ??
		lines[0]!;
	const before = sourceOffset - 1;
	let characterPx = line.fragments[0]?.xPx ?? 0;
	for (const fragment of line.fragments) {
		const start = fragment.sourceStart ?? 0;
		const end = fragment.sourceEnd ?? start + fragment.text.length;
		if (start > before) break;
		const length = Math.max(1, end - start);
		characterPx = fragment.xPx + (fragment.widthPx * Math.min(length, before - start)) / length;
	}
	return { line: { start: line.yPx, size: line.heightPx }, characterPx };
}

/** The page box of a placed float: its position and what the print view draws. */
export function floatBox(
	blockId: string,
	float: LayoutFloat,
	index: number,
	position: FloatPlacement,
	inCell = false,
): LayoutFloatBox {
	// What is drawn is the frame before the turn.
	const { xPx, yPx, widthPx, heightPx } = float.turned ? quarterTurned(position) : position;
	const drawing = position.paint ?? float;
	return {
		blockId,
		index,
		originXPx: position.originXPx,
		originYPx: position.originYPx,
		...(float.relativeFromV !== undefined ? { relativeFromV: float.relativeFromV } : {}),
		xPx,
		yPx,
		widthPx,
		heightPx,
		...(float.turned ? { onSide: true } : {}),
		partName: float.partName,
		...(float.altText ? { altText: float.altText } : {}),
		...(float.transform ? { transform: float.transform } : {}),
		...(float.relativeHeight !== undefined ? { relativeHeight: float.relativeHeight } : {}),
		...(float.pictureFill ? { pictureFill: float.pictureFill } : {}),
		...(float.linkedPicture ? { linkedPicture: float.linkedPicture } : {}),
		...(float.shadow ? { shadow: float.shadow } : {}),
		contentType: float.contentType,
		...(drawing.chart ? { chart: drawing.chart } : {}),
		...(drawing.textBox ? { textBox: drawing.textBox } : {}),
		...(drawing.textBoxLayout ? { textBoxLayout: drawing.textBoxLayout } : {}),
		...(drawing.groupTextBoxes ? { groupTextBoxes: drawing.groupTextBoxes } : {}),
		behindText: Boolean(float.behindText),
		...(position.bottomClamped && { bottomClamped: true }),
		...(float.wrap ? { wrap: float.wrap } : {}),
		...(float.wrapText ? { wrapText: float.wrapText } : {}),
		...(float.wrapSidesPx ? { wrapSidesPx: float.wrapSidesPx } : {}),
		...(float.wrapVerticalPx ? { wrapVerticalPx: float.wrapVerticalPx } : {}),
		...(float.wrapPolygon ? { wrapPolygon: float.wrapPolygon } : {}),
		...(float.allowOverlap === false ? { allowOverlap: false } : {}),
		...(inCell ? { inCell: true } : {}),
		...(float.reviewStyle
			? { revision: { style: float.reviewStyle, anchorOffset: float.sourceOffset ?? 0 } }
			: {}),
	};
}
