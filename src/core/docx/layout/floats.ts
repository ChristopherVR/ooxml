import type { LayoutColumns, LayoutFloat, LayoutParagraph } from './input';
import type { LayoutColumnBox, LayoutFloatBox, LayoutLine, LayoutPageBox } from './result';
import { floatExclusion, wrapsText } from './wrap';

export const FLOAT_WRAP_NOTE =
	'Text wraps around floating pictures on their largest side, or on both sides of a square, tight or through picture whose wrapText is bothSides (all use the picture’s rectangle, not its outline); lines continuing onto a later page keep their wrapped widths.';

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
		case 'insideMargin':
			return frames.leftMargin;
		case 'rightMargin':
		case 'outsideMargin':
			return frames.rightMargin;
		case 'character':
			return frames.characterPx === undefined
				? frames.column
				: { start: frames.characterPx, size: 0 };
		default:
			// `column`, Word's default.
			return frames.column;
	}
}

function verticalSpan(from: FloatFrame['relativeFromV'], frames: FloatFrames): Span {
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
): LayoutFloat[] | undefined {
	// An object reaching another column, or an out-of-flow frame, still needs page-wide wrapping.
	if (!paragraph.floats?.length || paragraph.textFrame || (columns?.count ?? 1) > 1) return;
	const floats = paragraph.floats.filter(
		(float) =>
			float.wrap === 'topAndBottom' &&
			(float.sourceOffset ?? 0) === 0 &&
			(!float.relativeFromV || float.relativeFromV === 'paragraph') &&
			(float.alignV === 'top' || (!float.alignV && !float.offsetYPx && !float.offsetYPercent)) &&
			float.relativeFromH !== 'character' &&
			!float.textBox,
	);
	return floats.length ? floats : undefined;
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
): FloatFrames {
	const left = page.marginLeftPx;
	return {
		evenPage: page.index % 2 === 1,
		page: { start: 0, size: page.widthPx },
		margin: { start: left, size: page.widthPx - left - page.marginRightPx },
		leftMargin: { start: 0, size: left },
		rightMargin: { start: page.widthPx - page.marginRightPx, size: page.marginRightPx },
		column: { start: left + column.xPx, size: column.widthPx },
		pageV: { start: 0, size: page.heightPx },
		marginV: {
			start: page.marginTopPx,
			size: page.heightPx - page.marginTopPx - page.marginBottomPx,
		},
		topMargin: { start: 0, size: page.marginTopPx },
		bottomMargin: { start: page.heightPx - page.marginBottomPx, size: page.marginBottomPx },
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
): number {
	if (align === 'center') return area.start + (area.size - size) / 2;
	if (align === 'right' || align === 'bottom' || align === 'outside')
		return area.start + area.size - size;
	if (align) return area.start;
	if (percent !== undefined) return area.start + (area.size * percent) / 100;
	return area.start + (offset ?? 0);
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
	return {
		xPx: place(h, widthPx, float.alignH, float.offsetXPx, float.offsetXPercent),
		yPx: place(v, heightPx, float.alignV, float.offsetYPx, float.offsetYPercent),
		originXPx: h.start,
		originYPx: v.start,
		widthPx,
		heightPx,
		...(paint ? { paint } : {}),
	};
}

function wrappingBottomLimit(frames: FloatFrames, keepAboveMargin: boolean): number {
	const area = keepAboveMargin ? frames.marginV : frames.pageV;
	return area.start + area.size;
}

/** Places a float on the page, applying Word's constraints at the edges. */
export function placeInPageFrames(
	float: LayoutFloat,
	frames: FloatFrames,
	keepWrappingFloatsAboveBottomMargin = false,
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
	if (wrapsText(float) && isParagraphAnchoredV(float)) {
		const anchorLine = frames.line ?? frames.paragraph;
		const top =
			wrappingBottomLimit(frames, keepWrappingFloatsAboveBottomMargin) - position.heightPx;
		// Word shifts a wrapping object upward when there is room below the anchor line.
		if (top >= anchorLine.start + anchorLine.size + (float.wrapTopPx ?? 0) - 1e-6)
			position.yPx = Math.min(position.yPx, top);
	}
	return position;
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
 * next page. An object that can shift upward without covering its anchor line stays on its page.
 */
export function floatExceedsBottomLimit(
	page: LayoutPageBox,
	column: Pick<LayoutColumnBox, 'xPx' | 'widthPx'>,
	paragraph: { topPx: number; heightPx: number; spaceBeforePx?: number },
	lines: readonly LayoutLine[],
	float: LayoutFloat,
	keepWrappingFloatsAboveBottomMargin = false,
	crowdedAnchor = false,
): boolean {
	if (!wrapsText(float) || !isParagraphAnchoredV(float)) return false;
	const containsTable = float.textBoxLayout?.blocks.some((block) => block.kind === 'table');
	const frames = pageFrames(page, column, paragraph, anchorPoint(lines, float.sourceOffset));
	const { yPx, heightPx } = placeInPageFrames(float, frames, keepWrappingFloatsAboveBottomMargin);
	const limit = wrappingBottomLimit(frames, keepWrappingFloatsAboveBottomMargin);
	if (float.textBox?.autofit === 'shape') {
		// Ordinary autofitted text boxes can extend past the anchor. Moving a table-bearing box
		// that fits on a fresh page keeps its rows within the printable area.
		if (!crowdedAnchor && !containsTable) return false;
		const fresh = pageFrames(
			page,
			column,
			{ topPx: page.marginTopPx, heightPx: paragraph.heightPx },
			anchorPoint(lines, float.sourceOffset),
		);
		const placed = placeInPageFrames(float, fresh, keepWrappingFloatsAboveBottomMargin);
		if (placed.yPx + placed.heightPx > limit) return false;
	}
	return yPx + heightPx > limit + 1e-6;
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
	position: ReturnType<typeof placeInFrames>,
	inCell = false,
): LayoutFloatBox {
	const { widthPx, heightPx } = position;
	const drawing = position.paint ?? float;
	return {
		blockId,
		index,
		originXPx: position.originXPx,
		originYPx: position.originYPx,
		...(float.relativeFromV !== undefined ? { relativeFromV: float.relativeFromV } : {}),
		xPx: position.xPx,
		yPx: position.yPx,
		widthPx,
		heightPx,
		partName: float.partName,
		...(float.altText ? { altText: float.altText } : {}),
		...(float.transform ? { transform: float.transform } : {}),
		...(float.relativeHeight !== undefined ? { relativeHeight: float.relativeHeight } : {}),
		...(float.pictureFill ? { pictureFill: float.pictureFill } : {}),
		...(float.shadow ? { shadow: float.shadow } : {}),
		contentType: float.contentType,
		...(drawing.chart ? { chart: drawing.chart } : {}),
		...(drawing.textBox ? { textBox: drawing.textBox } : {}),
		...(drawing.textBoxLayout ? { textBoxLayout: drawing.textBoxLayout } : {}),
		...(drawing.groupTextBoxes ? { groupTextBoxes: drawing.groupTextBoxes } : {}),
		behindText: Boolean(float.behindText),
		...(float.wrap ? { wrap: float.wrap } : {}),
		...(float.wrapText ? { wrapText: float.wrapText } : {}),
		...(float.wrapSidesPx ? { wrapSidesPx: float.wrapSidesPx } : {}),
		...(float.wrapTopPx ? { wrapTopPx: float.wrapTopPx } : {}),
		...(float.wrapBottomPx ? { wrapBottomPx: float.wrapBottomPx } : {}),
		...(inCell ? { inCell: true } : {}),
	};
}
