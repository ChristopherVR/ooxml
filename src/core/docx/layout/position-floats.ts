import { cellParagraphs } from './table-cell-layout';
import { clearOfOverlaps, wrappedLineStartPx } from './float-overlap';
import {
	anchorPoint,
	floatBox,
	isParagraphAnchoredV,
	pageFrames,
	paragraphStartWraps,
	placeInFrames,
	placeBodyFloat,
} from './floats';
import { wrapsText } from './wrap';
import {
	placeNonWrappingSibling,
	trackBesideWrappingSiblings,
	type AnchoredFloat,
} from './float-shared-anchor';
import { drawingSizePage, sizeRelativeFloat } from './float-relative-size';
import type { LayoutDocumentInput, LayoutFloat, LayoutParagraph } from './input';
import {
	cellVerticalOffset,
	type LayoutColumnBox,
	type LayoutFloatBox,
	type LayoutPageBox,
	type LayoutParagraphBox,
	type LayoutTableBox,
} from './result';

/** Every paragraph with floating objects, in the body and in table cells (nested ones too). */
function anchorParagraphs(
	input: LayoutDocumentInput,
	flowWraps?: WeakSet<LayoutFloat>,
): Map<string, LayoutFloat[]> {
	const floatsById = new Map<string, LayoutFloat[]>();
	const add = (paragraph: LayoutParagraph) => {
		if (paragraph.floats?.length) floatsById.set(paragraph.id, paragraph.floats);
	};
	for (const section of input.sections)
		for (const block of section.blocks)
			if (block.kind === 'paragraph') {
				add(block);
				if (flowWraps)
					for (const float of paragraphStartWraps(
						block,
						section.columns,
						section.story ? undefined : section.page,
					) ?? [])
						flowWraps.add(float);
			} else
				for (const row of block.rows)
					for (const cell of row.cells) cellParagraphs(cell).forEach(add);
	return floatsById;
}

/**
 * A table's floating objects on the page: one laid out in its cell (`cell-floats.ts`) is moved
 * from its paragraph box onto the page; one positioned on the page (`layoutInCell="0"` before
 * mode 15) takes the page's frames, with the row as its paragraph, as Word 2010 places it.
 */
function tableFloats(
	page: LayoutPageBox,
	pageNumber: number,
	originYPx: number,
	column: LayoutColumnBox,
	table: LayoutTableBox,
	floatsById: ReadonlyMap<string, LayoutFloat[]>,
	placed: Set<string>,
	boxes: LayoutFloatBox[],
): void {
	const left = page.marginLeftPx + column.xPx + (table.xPx ?? 0);
	const top = originYPx + table.yPx;
	const sizePage = drawingSizePage(page, pageNumber);
	for (const row of table.rows)
		row.cells.forEach((paragraphs, cellIndex) => {
			const geometry = row.geometry?.[cellIndex];
			const contentLeft = left + (geometry ? geometry.xPx + geometry.paddingLeftPx : 0);
			const rowTop = top + row.yPx;
			const shift = geometry ? cellVerticalOffset(geometry, row.heightPx) : 0;
			for (const box of paragraphs) {
				const floats = floatsById.get(box.blockId);
				if (!floats || placed.has(box.blockId)) continue;
				placed.add(box.blockId);
				const boxLeft = contentLeft + (box.xPx ?? 0);
				const boxTop = rowTop + shift + box.yPx;
				for (const [position, authored] of floats.entries()) {
					const float = sizeRelativeFloat(authored, sizePage);
					const index = float.index ?? position;
					const local = box.floats?.find((item) => item.index === index);
					if (local)
						boxes.push(
							floatBox(
								box.blockId,
								float,
								index,
								{
									...local,
									xPx: boxLeft + local.xPx,
									yPx: boxTop + local.yPx,
									originXPx: boxLeft + local.originXPx,
									originYPx: boxTop + local.originYPx,
								},
								true,
							),
						);
					else if (float.layoutInCell === false) {
						// Word's legacy paragraph frame inside a floating table starts at the
						// row's offset in the story, before the page's top margin is added.
						const paragraphTop = table.floating ? rowTop - originYPx : rowTop;
						boxes.push(
							floatBox(
								box.blockId,
								float,
								index,
								placeInFrames(
									float,
									pageFrames(
										page,
										column,
										{ topPx: paragraphTop, heightPx: row.heightPx },
										undefined,
										pageNumber,
									),
								),
							),
						);
					}
				}
			}
		});
}

/**
 * Positions each paragraph's floating pictures on the page that contains their anchor, from their
 * `wp:positionH`/`wp:positionV` reference frame, alignment and offset, and the floating objects
 * of table cells where their cells placed them. Returns whether any were placed.
 */
export function positionFloats(
	input: LayoutDocumentInput,
	pages: LayoutPageBox[],
	/** A header or footer starts at its own page distance. */
	storyTopPx?: number,
	/** Pictures already accounted for by their paragraph's flow. */
	flowedWraps?: WeakSet<LayoutFloatBox>,
	/** The displayed page number of a header or footer's physical page. */
	storyPageNumber?: number,
): boolean {
	const flowWraps = flowedWraps && new WeakSet<LayoutFloat>();
	const floatsById = anchorParagraphs(input, flowWraps);
	if (!floatsById.size) return false;
	const followingSegment = new Map<LayoutParagraphBox, number>();
	const lastSegment = new Map<string, LayoutParagraphBox>();
	for (const page of pages)
		for (const column of page.columns)
			for (const block of column.blocks) {
				if (block.kind !== 'paragraph' || !floatsById.has(block.blockId)) continue;
				const previous = lastSegment.get(block.blockId);
				const start = block.lines[0]?.sourceStart;
				if (previous && start !== undefined && start > (previous.lines[0]?.sourceStart ?? 0))
					followingSegment.set(previous, start);
				lastSegment.set(block.blockId, block);
			}
	const placed = new Set<string>();
	const placedFloats = new Set<LayoutFloat>();
	const pageNumbers = storyPageNumber === undefined ? input.pageNumberValues?.(pages) : undefined;
	for (const page of pages) {
		const pageNumber = storyPageNumber ?? pageNumbers?.[page.index] ?? page.index + 1;
		const sizePage = drawingSizePage(page, pageNumber);
		const boxes: LayoutFloatBox[] = [];
		const originYPx = storyTopPx ?? page.marginTopPx;
		for (const column of page.columns) {
			const section = input.sections[column.sectionIndex ?? page.sectionIndex];
			const keepWrappingFloatsAboveBottomMargin =
				storyTopPx === undefined && section?.keepWrappingFloatsAboveBottomMargin === true;
			for (const block of column.blocks) {
				if (block.kind === 'table') {
					tableFloats(page, pageNumber, originYPx, column, block, floatsById, placed, boxes);
					continue;
				}
				const floats = floatsById.get(block.blockId);
				if (!floats) continue;
				const paragraph = {
					topPx: originYPx + block.yPx,
					heightPx: block.heightPx,
					spaceBeforePx: block.spaceBeforePx ?? 0,
				};
				const siblings: AnchoredFloat[] = [];
				const line = block.lines[0];
				const lineStartPx =
					storyTopPx === undefined && line
						? wrappedLineStartPx(
								boxes,
								{ startPx: page.marginLeftPx + column.xPx, widthPx: column.widthPx },
								{
									topPx: paragraph.topPx + line.yPx,
									bottomPx: paragraph.topPx + line.yPx + line.heightPx,
								},
							)
						: undefined;
				for (const [position, authored] of floats.entries()) {
					const next = followingSegment.get(block);
					if (
						placedFloats.has(authored) ||
						(next !== undefined &&
							authored.sourceOffset !== undefined &&
							authored.sourceOffset >= next)
					)
						continue;
					placedFloats.add(authored);
					const float = sizeRelativeFloat(authored, sizePage);
					const frames = pageFrames(
						page,
						column,
						paragraph,
						anchorPoint(block.lines, float.sourceOffset),
						pageNumber,
					);
					if (lineStartPx !== undefined) frames.column = { ...frames.column, start: lineStartPx };
					const placedAt =
						storyTopPx === undefined
							? placeBodyFloat(float, frames, keepWrappingFloatsAboveBottomMargin)
							: placeInFrames(float, frames);
					// An autofitted box kept with its anchor can move up to the paper edge
					// when it would otherwise cut off its last lines.
					if (
						storyTopPx === undefined &&
						float.textBoxLayout &&
						float.textBox?.autofit === 'shape' &&
						!float.textBox.link &&
						wrapsText(float) &&
						isParagraphAnchoredV(float) &&
						placedAt.heightPx <= page.heightPx - page.marginTopPx
					)
						placedAt.yPx = Math.min(placedAt.yPx, page.heightPx - placedAt.heightPx);
					// A wrapping object positioned well below its paragraph that would pass the bottom
					// margin moves up to end there; the paragraph stays on its page
					// (R-ancre-bas-2: square or top-and-bottom, past the margin or the paper; M-76 p. 3).
					else if (
						storyTopPx === undefined &&
						keepWrappingFloatsAboveBottomMargin &&
						wrapsText(float) &&
						isParagraphAnchoredV(float) &&
						float.textBox?.autofit !== 'shape'
					) {
						const limit = page.heightPx - page.marginBottomPx;
						const raised = limit - placedAt.heightPx;
						if (
							placedAt.yPx + placedAt.heightPx > limit + 1e-6 &&
							raised >= paragraph.topPx + paragraph.heightPx - 1e-6
						)
							placedAt.yPx = raised;
					}
					siblings.push({ float, frames, index: float.index ?? position, position: placedAt });
				}
				const firstLine = block.lines[0];
				const track =
					section?.nonWrappingFloatsFollowText && siblings.length > 1 && firstLine
						? trackBesideWrappingSiblings(siblings, paragraph.topPx, firstLine.heightPx)
						: undefined;
				const columnRightPx = page.marginLeftPx + column.xPx + column.widthPx;
				for (const sibling of siblings) {
					const position = clearOfOverlaps(
						track ? placeNonWrappingSibling(sibling, track) : sibling.position,
						sibling.float.allowOverlap,
						boxes,
						columnRightPx,
					);
					const box = floatBox(block.blockId, sibling.float, sibling.index, position);
					if (flowWraps?.has(sibling.float)) flowedWraps?.add(box);
					boxes.push(box);
				}
			}
		}
		if (boxes.length)
			page.floats = boxes.sort((a, b) => (a.relativeHeight ?? 0) - (b.relativeHeight ?? 0));
	}
	return true;
}
