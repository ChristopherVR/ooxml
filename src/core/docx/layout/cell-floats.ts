// Floating objects (`wp:anchor`) anchored in a table cell, laid out in that cell as Word does:
// measured with Word 16 in `docx/__fixtures__/cell-floats` (compatibility modes 14 and 15).
// - From mode 15 every such object is laid out in its cell (`layoutInCell` is ignored); before
//   mode 15 only with `layoutInCell="1"`, and `"0"` positions it on the page (`position-floats.ts`).
// - Its frames are the cell's: `column`, `margin` and `character` the cell's text area, `page` the
//   cell's edges, `leftMargin`/`rightMargin` (and inside/outside) the cell margins beside the text,
//   and every vertical frame but `paragraph` and `line` the cell's text area. A wrapping object
//   starts at or below the top of the text area. An unwrapped object can have a negative offset.
// - Wrapping (square, tight, through, top and bottom) takes room from the cell's text the way it
//   does in the body, and the row grows to hold the object; in front of or behind text it does
//   neither.
import { anchorPoint, pageFrames, placeInFrames, type FloatFrames, type Span } from './floats';
import type { LayoutFloat, LayoutParagraph } from './input';
import type { TextMeasurer } from './measure';
import { layoutParagraph, type ParagraphLayoutResult } from './paragraph-layout';
import type { LayoutCellFloat, LayoutPageBox, LayoutParagraphBox } from './result';
import { offsetParagraphFrame } from './result';
import { cellSpacingBefore, crossesTextFrame } from './table-content';
import { floatExclusion, lineBoxesFor, wrapsText, type Exclusion } from './wrap';
import { sizeRelativeFloat, type DrawingSizePage } from './float-relative-size';

/** The cell margins beside a cell's text area, for the frames that reach past it. */
export interface CellSides {
	paddingLeftPx: number;
	paddingRightPx: number;
	page?: LayoutPageBox;
	drawingSizePage?: DrawingSizePage;
}

/** Whether a paragraph's float is laid out in its table cell rather than on the page. */
export function laidOutInCell(float: LayoutFloat): boolean {
	return float.layoutInCell !== false;
}

/**
 * The frames of an object in a cell, with x from the cell's text area and y from the cell's top:
 * `widthPx` and `heightPx` describe the text area, whose top is `topPx` below the cell's edge.
 */
export function cellFrames(
	cell: CellSides & { widthPx: number; heightPx: number; topPx: number },
	paragraph: Span,
	anchor?: { line: Span; characterPx: number },
): FloatFrames {
	const text = { start: 0, size: cell.widthPx };
	const box = { start: cell.topPx, size: cell.heightPx };
	return {
		page: {
			start: -cell.paddingLeftPx,
			size: cell.paddingLeftPx + cell.widthPx + cell.paddingRightPx,
		},
		margin: text,
		column: text,
		leftMargin: { start: -cell.paddingLeftPx, size: cell.paddingLeftPx },
		rightMargin: { start: cell.widthPx, size: cell.paddingRightPx },
		pageV: box,
		marginV: box,
		topMargin: box,
		bottomMargin: box,
		paragraph,
		...(anchor
			? {
					line: { start: paragraph.start + anchor.line.start, size: anchor.line.size },
					characterPx: anchor.characterPx,
				}
			: {}),
	};
}

/** Where a float sits in its cell, allowing an unwrapped object to extend above the text area. */
export function placeInCell(
	float: LayoutFloat,
	cell: CellSides & { widthPx: number; heightPx: number; topPx: number },
	paragraph: Span,
	lines: ParagraphLayoutResult['lines'],
	spaceBeforePx = 0,
): ReturnType<typeof placeInFrames> {
	const frames = cellFrames(cell, paragraph, anchorPoint(lines, float.sourceOffset));
	frames.paragraph = {
		start: paragraph.start - spaceBeforePx,
		size: paragraph.size + spaceBeforePx,
	};
	// Word uses page-relative sizes even when the drawing's position comes from its cell.
	const sizing =
		float.relativeSize && cell.page
			? pageFrames(cell.page, { xPx: 0, widthPx: cell.widthPx }, { topPx: 0, heightPx: 0 })
			: undefined;
	const placed = placeInFrames(float, frames, sizing);
	const right = cell.widthPx + cell.paddingRightPx - placed.widthPx;
	const wraps = wrapsText(float);
	return {
		...placed,
		xPx: wraps ? Math.max(-cell.paddingLeftPx, Math.min(placed.xPx, right)) : placed.xPx,
		yPx: wraps || float.alignV !== undefined ? Math.max(cell.topPx, placed.yPx) : placed.yPx,
	};
}

const overlaps = (exclusions: readonly Exclusion[], topPx: number, heightPx: number) =>
	exclusions.some((item) => item.yPx < topPx + heightPx && item.yPx + item.heightPx > topPx);

/**
 * Stacks a cell's paragraphs (as `stackParagraphs` does) with the floating objects anchored in
 * them laid out in the cell: each object's position goes on its paragraph's box, the text after
 * and beside a wrapping object runs around it, and the content reaches at least its bottom.
 */
export function stackFloatingCell(
	paragraphs: LayoutParagraph[],
	widthPx: number,
	measurer: TextMeasurer,
	note: (message: string) => void,
	topPx: number,
	startTokens: ReadonlyMap<string, import('./text-breaks').TokenPosition> | undefined,
	cell: CellSides | undefined,
	addParagraphSpacing: boolean,
	/** Areas already taken in the cell, such as a nested floating table's frame. */
	taken: readonly Exclusion[] = [],
): { heightPx: number; boxes: LayoutParagraphBox[] } {
	const start = (paragraph: LayoutParagraph) => startTokens?.get(paragraph.id) ?? 0;
	const plain = paragraphs.map((paragraph) =>
		layoutParagraph(paragraph, widthPx, measurer, note, undefined, start(paragraph)),
	);
	const spacesBefore = plain.map((layout, index) =>
		cellSpacingBefore(
			layout.spacingBeforePx,
			plain[index - 1]?.spacingAfterPx ?? 0,
			addParagraphSpacing || crossesTextFrame(paragraphs[index - 1], paragraphs[index]!),
		),
	);
	const heightPx = plain.reduce(
		(height, layout, index) =>
			height + spacesBefore[index]! + layout.contentHeightPx + layout.spacingAfterPx,
		0,
	);
	const frame = { paddingLeftPx: 0, paddingRightPx: 0, ...cell, widthPx, heightPx, topPx };
	const exclusions: Exclusion[] = [...taken];
	const boxes: LayoutParagraphBox[] = [];
	let y = topPx;
	let bottom = 0;
	paragraphs.forEach((paragraph, index) => {
		let layout = plain[index]!;
		const spaceBeforePx = spacesBefore[index]!;
		y += spaceBeforePx;
		const top = y;
		// Only this paragraph's own pictures give its space before back below them.
		const ownExclusions = new Set<Exclusion>();
		const wrapped = () =>
			layoutParagraph(
				paragraph,
				widthPx,
				measurer,
				note,
				ownExclusions.size
					? lineBoxesFor(
							exclusions.map((item) => {
								if (!item.keepsSpaceBefore || ownExclusions.has(item)) return item;
								const { keepsSpaceBefore: _other, ...rest } = item;
								return rest;
							}),
							top,
							0,
							widthPx,
							undefined,
							{ id: paragraph.id, beforePx: spaceBeforePx },
						)
					: lineBoxesFor(exclusions, top, 0, widthPx),
				start(paragraph),
			);
		if (overlaps(exclusions, top, layout.contentHeightPx)) layout = wrapped();
		const floats: LayoutCellFloat[] = [];
		// A paragraph continued from an earlier page keeps its objects where it started.
		const own = start(paragraph) || !cell ? [] : (paragraph.floats ?? []).filter(laidOutInCell);
		let wraps = false;
		for (const [position, authored] of own.entries()) {
			const float = sizeRelativeFloat(authored, cell?.drawingSizePage);
			const placed = placeInCell(
				float,
				frame,
				{ start: top, size: layout.contentHeightPx },
				layout.lines,
				spaceBeforePx,
			);
			floats.push({
				index: float.index ?? position,
				...placed,
				yPx: placed.yPx - top,
				originYPx: placed.originYPx - top,
			});
			if (!wrapsText(float)) continue;
			wraps = true;
			// Placed from the paragraph's top, before its space before (`placeInCell`).
			const exclusion: Exclusion = {
				...floatExclusion({ ...float, ...placed }, paragraph.id),
				keepsSpaceBefore: true,
			};
			ownExclusions.add(exclusion);
			exclusions.push(exclusion);
			bottom = Math.max(bottom, placed.yPx + placed.heightPx);
		}
		if (wraps && overlaps(exclusions, top, layout.contentHeightPx)) layout = wrapped();
		const paragraphFrame = offsetParagraphFrame(layout.frame, layout.lines[0]?.gapBeforePx);
		const lines = layout.lines.map((line) => ({ ...line }));
		const last = lines.at(-1);
		if (last && layout.spacingAfterPx > 0) last.spaceAfterPx = layout.spacingAfterPx;
		boxes.push({
			kind: 'paragraph',
			blockId: paragraph.id,
			yPx: top,
			heightPx: layout.contentHeightPx,
			lines,
			...(spaceBeforePx ? { spaceBeforePx } : {}),
			...(paragraphFrame ? { frame: paragraphFrame } : {}),
			...(floats.length ? { floats } : {}),
		});
		y += layout.contentHeightPx + layout.spacingAfterPx;
	});
	return { heightPx: Math.max(y, bottom), boxes };
}

/** Whether a cell's paragraphs hold an object laid out in the cell. */
export function hasCellFloats(paragraphs: readonly LayoutParagraph[]): boolean {
	return paragraphs.some((paragraph) => paragraph.floats?.some(laidOutInCell));
}
