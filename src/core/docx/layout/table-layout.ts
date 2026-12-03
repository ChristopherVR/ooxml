import { reflowNestedFragments } from './nested-fragment-edges';
import { cellContentBottom } from './table-content';
import type { TextMeasurer } from './measure';
import { layoutParagraph } from './paragraph-layout';
import { tokenPosition, type TokenPosition } from './text-breaks';
import type { LayoutParagraph, LayoutTableRow } from './input';
import type { LayoutCellGeometry, LayoutParagraphBox, LayoutTableBox } from './result';
import { stackCellBlocks } from './table-cell-layout';
import { hasCellFloats, stackFloatingCell, type CellSides } from './cell-floats';
import { sizeRelativeFloat, type DrawingSizePage } from './float-relative-size';

export interface RowLayout {
	heightPx: number;
	minimumHeightPx?: number;
	cells: LayoutParagraphBox[][];
	geometry: LayoutCellGeometry[];
	cellTables?: LayoutTableBox[][];
	/** Final physical edge reserved until a following row shares it. */
	borderBottomPx?: number;
	/** Vertical cell margins apply to every physical row fragment. */
	cellPadding?: { top: number; bottom: number }[];
	/** Space after the last paragraph of each cell (px): it belongs to the end of the story, so a
	 * continuation fragment keeps it even though the paragraph boxes do not carry it. */
	trailingPx?: number[];
}

/**
 * Lays out paragraphs stacked top to bottom (a table cell's or a footnote's content). In a cell
 * (`cell` given), floating objects anchored in the paragraphs are laid out in it.
 */
export function stackParagraphs(
	paragraphs: LayoutParagraph[],
	widthPx: number,
	measurer: TextMeasurer,
	note: (message: string) => void,
	topPx = 0,
	startTokens?: ReadonlyMap<string, TokenPosition>,
	cell?: CellSides,
	addParagraphSpacing = false,
): { heightPx: number; boxes: LayoutParagraphBox[] } {
	if (cell && hasCellFloats(paragraphs))
		return stackFloatingCell(paragraphs, widthPx, measurer, note, topPx, startTokens, cell);
	let y = topPx;
	let previousAfterPx = 0;
	const boxes: LayoutParagraphBox[] = [];
	for (let i = 0; i < paragraphs.length; i++) {
		const paragraph = paragraphs[i]!;
		const layout = layoutParagraph(
			paragraph,
			widthPx,
			measurer,
			note,
			undefined,
			startTokens?.get(paragraph.id) ?? 0,
		);
		// Word collapses adjacent after/before spacing inside cells too unless doNotUseHTMLParagraphAutoSpacing (#604).
		const spacingBeforePx =
			i > 0 && !addParagraphSpacing
				? Math.max(0, layout.spacingBeforePx - previousAfterPx)
				: layout.spacingBeforePx;
		y += spacingBeforePx;
		const top = y;
		const lines = layout.lines.map((line) => ({ ...line }));
		if (layout.spacingAfterPx > 0 && lines.length)
			lines[lines.length - 1]!.spaceAfterPx = layout.spacingAfterPx;
		boxes.push({
			kind: 'paragraph',
			blockId: paragraph.id,
			yPx: top,
			heightPx: layout.contentHeightPx,
			lines,
			...(spacingBeforePx ? { spaceBeforePx: spacingBeforePx } : {}),
			...(layout.frame ? { frame: layout.frame } : {}),
		});
		y += layout.contentHeightPx + layout.spacingAfterPx;
		previousAfterPx = layout.spacingAfterPx;
	}
	return { heightPx: y, boxes };
}

/**
 * Lays out one table row. Cells take their grid position and width when the table has a grid,
 * otherwise the table width split evenly, and their content is inset by the cell margins.
 */
export function layoutRow(
	row: LayoutTableRow,
	tableWidthPx: number,
	measurer: TextMeasurer,
	note: (message: string) => void,
	remaining?: LayoutParagraphBox[][],
	startTokens?: ReadonlyMap<string, TokenPosition>,
	frameBorders = false,
	frameLeftBorderPx?: number,
	physicalFragments = reflowNestedFragments(row),
	drawingSizePage?: DrawingSizePage,
): RowLayout {
	const count = row.cells.length || 1;
	let x = 0;
	const geometry: LayoutCellGeometry[] = [];
	const laidOut = row.cells.map((cell) => {
		const continuation = remaining?.[geometry.length];
		const starts = continuation
			? new Map(
					continuation.map((box) => [
						box.blockId,
						tokenPosition(box.lines[0]?.firstToken ?? 0, box.lines[0]?.firstTokenOffset),
					]),
				)
			: startTokens;
		const widthPx = cell.widthPx ?? tableWidthPx / count;

		const margins = cell.padding ?? { top: 0, right: 0, bottom: 0, left: 0 };
		const leftBorder = frameBorders ? (cell.borders?.left?.widthPx ?? 0) : 0;
		const rightBorder = frameBorders ? (cell.borders?.right?.widthPx ?? 0) : 0;
		const top = margins.top + (cell.borders?.top?.widthPx ?? 0);
		const padding = frameBorders
			? {
					top,
					bottom: margins.bottom,
					left: leftBorder / 2 + Math.max(margins.left, leftBorder / 2),
					right: Math.max(margins.right, rightBorder / 2) - rightBorder / 2,
				}
			: { ...margins, top };
		const externalRight =
			frameBorders && geometry.length === row.cells.length - 1 ? rightBorder : 0;
		const paintWidth =
			widthPx + (frameBorders ? (leftBorder - rightBorder) / 2 + externalRight : 0);
		const frameX = frameBorders ? ((frameLeftBorderPx ?? leftBorder) - leftBorder) / 2 : 0;
		const content = stackCellBlocks(
			cell,
			Math.max(1, paintWidth - padding.left - padding.right - externalRight),
			measurer,
			note,
			padding.top,
			starts,
			physicalFragments,
			{
				paddingLeftPx: padding.left,
				paddingRightPx: padding.right + externalRight,
				...(drawingSizePage ? { drawingSizePage } : {}),
			},
		);
		const heightPx = content.heightPx + padding.bottom;
		let alignContentHeightPx = heightPx;
		if (cell.verticalAlign === 'bottom' || cell.verticalAlign === 'center') {
			const boxById = new Map(content.boxes.map((b) => [b.blockId, b]));
			for (const paragraph of cell.paragraphs) {
				const box = boxById.get(paragraph.id);
				if (!box || !paragraph.floats?.length) continue;
				for (const authored of paragraph.floats) {
					const float = sizeRelativeFloat(authored, drawingSizePage);
					if (float.wrap && float.wrap !== 'none') continue;
					if (float.relativeFromV && float.relativeFromV !== 'paragraph') continue;
					const floatBottom = box.yPx + (float.offsetYPx ?? 0) + float.heightPx + padding.bottom;
					if (floatBottom > alignContentHeightPx) alignContentHeightPx = floatBottom;
				}
			}
		}
		geometry.push({
			xPx: (cell.xPx ?? x) + frameX,
			widthPx: paintWidth,
			...(frameBorders ? { borderInsetsReserved: true, borderTopMarginPx: margins.top } : {}),
			paddingLeftPx: padding.left,
			paddingRightPx: padding.right + externalRight,
			contentHeightPx: alignContentHeightPx,
			...(cell.borders ? { borders: cell.borders } : {}),
			...(cell.shading ? { shading: cell.shading } : {}),
			...(cell.verticalAlign ? { verticalAlign: cell.verticalAlign } : {}),
			...(cell.rowSpan ? { mergeRows: cell.rowSpan } : {}),
		});
		x = (cell.xPx ?? x) + widthPx;
		const trailingPx = content.tables?.length
			? 0
			: Math.max(0, content.heightPx - cellContentBottom(content.boxes));
		return { heightPx, boxes: content.boxes, tables: content.tables ?? [], trailingPx, top };
	});
	// The text of a vertically merged cell is sized with the rows it spans, not with its first row.
	const content = Math.max(
		0,
		...laidOut.map((cell, index) =>
			(row.cells[index]?.rowSpan ?? 1) > 1 && !row.mergedTextInRow ? 0 : cell.heightPx,
		),
	);
	// Word's minimum height is the space between the horizontal borders: the top border adds to it.
	const topBorder = Math.max(0, ...row.cells.map((cell) => cell.borders?.top?.widthPx ?? 0));
	const minimumHeightPx = row.heightRule !== 'exact' && row.heightPx ? row.heightPx + topBorder : 0;
	const heightPx =
		row.heightRule === 'exact' && row.heightPx !== undefined
			? row.heightPx + Math.max(0, ...row.cells.map((cell) => cell.padding?.bottom ?? 0))
			: Math.max(content, minimumHeightPx);
	if (frameBorders) for (const cell of geometry) cell.alignmentHeightPx = heightPx;
	const trailing = laidOut.map((cell) => cell.trailingPx);
	return {
		heightPx,
		...(minimumHeightPx ? { minimumHeightPx } : {}),
		cells: laidOut.map((cell) => cell.boxes),
		geometry,
		...(trailing.some((px) => px > 0) ? { trailingPx: trailing } : {}),
		...(laidOut.some((cell) => cell.tables.length)
			? { cellTables: laidOut.map((cell) => cell.tables) }
			: {}),
		cellPadding: row.cells.map((cell, index) => ({
			top: laidOut[index]!.top,
			bottom: cell.padding?.bottom ?? 0,
		})),
	};
}

export { splitRowAtHeight, type RowSplit } from './table-row-split';
