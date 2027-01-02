import { reservedBorderPx } from './border-reserve';
import { wordCellInset } from './table-cell-inset';
import { reflowNestedFragments } from './nested-fragment-edges';
import { cellContentBottom, cellSpacingBefore, entersTextFrame } from './table-content';
import type { TextMeasurer } from './measure';
import { layoutParagraph } from './paragraph-layout';
import { tokenPosition, type TokenPosition } from './text-breaks';
import type { LayoutParagraph, LayoutTableCell, LayoutTableRow } from './input';
import type {
	LayoutCellGeometry,
	LayoutPageBox,
	LayoutParagraphBox,
	LayoutTableBox,
} from './result';
import { stackCellBlocks } from './table-cell-layout';
import { hasCellFloats, stackFloatingCell, type CellSides } from './cell-floats';
import type { RotatedTableCell } from './rotated-table-cell-layout';
import { fontOf } from './paragraph-tokens';
import { sizeRelativeFloat, type DrawingSizePage } from './float-relative-size';

export interface RowLayout {
	heightPx: number;
	minimumHeightPx?: number;
	/**
	 * The minimum is the room a vertical merge's text needs below its earlier rows, not the row's
	 * own height: the row may start where its own first line fits and split, as Word does (p08).
	 */
	mergedMinimum?: true;
	/** With `mergedMinimum`: the minimum and the height of the row without the text of its merges. */
	own?: { minimumHeightPx: number; heightPx: number };
	cells: LayoutParagraphBox[][];
	geometry: LayoutCellGeometry[];
	cellTables?: LayoutTableBox[][];
	/** Final physical edge reserved until a following row shares it. */
	borderBottomPx?: number;
	/** The largest bottom margin of its cells, which the text of a merge that ends here keeps. */
	marginBottomPx?: number;
	/** Cell spacing: the row's space around its cells (table-cell-spacing.ts). */
	spacing?: import('./table-cell-spacing').RowSpacingLayout;
	/** Vertical cell margins apply to every physical row fragment. */
	cellPadding?: { top: number; bottom: number }[];
	/** Space after the last paragraph of each cell (px): it belongs to the end of the story, so a
	 * continuation fragment keeps it even though the paragraph boxes do not carry it. */
	trailingPx?: number[];
	rotatedCells?: ReadonlyMap<number, RotatedTableCell>;
}

export function borderedCellLeftInset(margin: number, border: number, clear = border): number {
	return border / 2 + Math.max(margin, clear / 2);
}

/**
 * Cell padding for a body table whose painters draw the left border inside the cell box and set
 * the text after it. Word starts the text at the cell margin or half the border, whichever is
 * wider, plus up to a quarter point (measured, `table-word-layout` v01-v03 and s07): a thick
 * border does not add its whole width to the margin. The right side mirrors it.
 */
function wordCellInsets(
	margins: { top: number; bottom: number; left: number; right: number },
	top: number,
	left = 0,
	right = 0,
	clear = { left, right },
) {
	return {
		top,
		bottom: margins.bottom,
		left: wordCellInset(margins.left, left, clear.left) - left,
		right: wordCellInset(margins.right, right, clear.right) + left,
	};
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
	/** Areas nested floating tables take in the cell; the text runs around them. */
	taken?: readonly import('./wrap').Exclusion[],
): { heightPx: number; boxes: LayoutParagraphBox[] } {
	if ((cell && hasCellFloats(paragraphs)) || taken?.length)
		return stackFloatingCell(
			paragraphs,
			widthPx,
			measurer,
			note,
			topPx,
			startTokens,
			cell,
			addParagraphSpacing,
			taken,
		);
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
		// Word collapses adjacent after/before spacing inside cells too unless doNotUseHTMLParagraphAutoSpacing
		// (#604), but not where a text frame starts.
		const spacingBeforePx = cellSpacingBefore(
			layout.spacingBeforePx,
			previousAfterPx,
			addParagraphSpacing || entersTextFrame(paragraphs[i - 1], paragraph),
		);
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

/** Word ignores continuing cell content when a cell of the row's own can size it. */
export function hidesVerticalMergeContinuations(row: LayoutTableRow): boolean {
	return row.cells.some(
		(cell) => !cell.verticalMerge || (cell.verticalMerge === 'restart' && (cell.rowSpan ?? 1) < 2),
	);
}

/** Preserve the metrics of authored blank marks on fixed/minimum rows (#843), not bare placeholders. */
export function hidesVerticalMergeContinuation(
	row: LayoutTableRow,
	cell: LayoutTableCell,
): boolean {
	return (
		cell.verticalMerge === 'continue' &&
		(row.heightPx === undefined ||
			(row.heightRule === 'atLeast' && cell.bareMergeMark) ||
			cell.paragraphs.some((paragraph) => paragraph.runs.some((run) => run.text.trim() !== '')))
	);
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
	const exactHeightPx = row.heightRule === 'exact' ? row.heightPx : undefined;
	const defaultMark =
		row.mergedRowMark && layoutParagraph(row.mergedRowMark.paragraph, tableWidthPx, measurer, note);
	// A minimum measures the space between the row's strokes. The widest top edge also
	// sets a common inset for text in every cell, even where the border is absent (#644).
	const rowMinHeight =
		row.heightRule === 'exact'
			? 0
			: Math.max(
					row.heightPx ?? 0,
					defaultMark
						? defaultMark.contentHeightPx + defaultMark.spacingBeforePx + defaultMark.spacingAfterPx
						: 0,
				);
	// Word sets the text of every cell below the row's widest top edge (measured, s18), counting
	// the top a vertical merge hides: a continued cell keeps the room of the stronger hidden edge.
	const rowTopBorder = frameBorders
		? Math.max(
				0,
				...row.cells.map((cell) =>
					reservedBorderPx(cell.borders?.top ?? cell.mergeRoomTop ?? cell.mergeEdges?.top),
				),
			)
		: 0;
	const topBorder = rowMinHeight ? rowTopBorder : 0;
	// Word places text below the row's largest top cell margin, in an exact row too, and keeps the
	// largest bottom one clear below it.
	const topMargin = Math.max(0, ...row.cells.map((cell) => cell.padding?.top ?? 0));
	const bottomMargin = Math.max(0, ...row.cells.map((cell) => cell.padding?.bottom ?? 0));
	let x = 0;
	const geometry: LayoutCellGeometry[] = [];
	let rotatedCells: Map<number, RotatedTableCell> | undefined;
	const hidesContinuations = hidesVerticalMergeContinuations(row);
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

		const margins = {
			top: topMargin,
			bottom: exactHeightPx === undefined ? bottomMargin : (cell.padding?.bottom ?? 0),
			left: cell.padding?.left ?? 0,
			right: cell.padding?.right ?? 0,
		};
		const leftBorder = frameBorders ? (cell.borders?.left?.widthPx ?? 0) : 0;
		const rightBorder = frameBorders ? (cell.borders?.right?.widthPx ?? 0) : 0;
		// Outside the frame model too, the text of every cell sits below the row's widest top edge
		// (M-100, M-115: a label cell without a top rule beside cells with one was set 0.5 pt high).
		const top =
			margins.top + Math.max(0, ...row.cells.map((c) => reservedBorderPx(c.borders?.top)));
		const padding = frameBorders
			? {
					top: margins.top + rowTopBorder,
					bottom: margins.bottom,
					left: borderedCellLeftInset(margins.left, leftBorder, cell.textEdgePx?.left),
					right: Math.max(
						0,
						Math.max(margins.right, (cell.textEdgePx?.right ?? rightBorder) / 2) - rightBorder / 2,
					),
				}
			: wordCellInsets(
					margins,
					top,
					cell.borders?.left?.widthPx,
					cell.borders?.right?.widthPx,
					cell.textEdgePx,
				);
		const externalRight =
			frameBorders && geometry.length === row.cells.length - 1 ? rightBorder : 0;
		const paintWidth =
			widthPx + (frameBorders ? (leftBorder - rightBorder) / 2 + externalRight : 0);
		const frameX = frameBorders ? ((frameLeftBorderPx ?? leftBorder) - leftBorder) / 2 : 0;
		const leftStyle = cell.borders?.left?.style;
		const rightStyle = cell.borders?.right?.style;
		const hidden = hidesContinuations && hidesVerticalMergeContinuation(row, cell);
		const rotation = hidden ? undefined : cell.textRotation;
		if (rotation) (rotatedCells ??= new Map()).set(geometry.length, { cell, rotation, padding });
		const noContent = !!rotation || hidden;
		const content: ReturnType<typeof stackCellBlocks> = noContent
			? { boxes: [], heightPx: padding.top }
			: stackCellBlocks(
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
						...(drawingSizePage
							? {
									drawingSizePage,
									...('index' in drawingSizePage ? { page: drawingSizePage as LayoutPageBox } : {}),
								}
							: {}),
					},
				);
		const naturalRotatedHeight =
			rotation && !row.heightPx && !cell.rowSpan
				? measurer.lineHeightOf(fontOf(cell.paragraphs[0]?.runs[0] ?? { text: '' }))
				: 0;
		const heightPx = content.heightPx + padding.bottom + naturalRotatedHeight;
		let alignContentHeightPx = heightPx;
		const alignVertically = cell.verticalAlign === 'bottom' || cell.verticalAlign === 'center';
		if (alignVertically) {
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
		const trailingPx = content.tables?.length
			? 0
			: Math.max(0, content.heightPx - cellContentBottom(content.boxes));
		geometry.push({
			xPx: (cell.xPx ?? x) + frameX,
			widthPx: paintWidth,
			...(frameBorders && (leftStyle === 'dotted' || leftStyle === 'dashed')
				? { patternLeftOffsetPx: -frameX }
				: {}),
			...(frameBorders && (rightStyle === 'dotted' || rightStyle === 'dashed')
				? { patternRightOffsetPx: widthPx - paintWidth - frameX }
				: {}),
			...(frameBorders ? { borderInsetsReserved: true, borderTopMarginPx: margins.top } : {}),
			paddingLeftPx: padding.left,
			paddingRightPx: padding.right + externalRight,
			contentHeightPx: alignContentHeightPx,
			...(exactHeightPx !== undefined && (alignVertically || frameBorders)
				? {
						// Word aligns within the authored height, below the top margin. The bottom margin,
						// which the content height counts, is added to the row under that height.
						alignmentHeightPx: exactHeightPx + margins.bottom,
					}
				: {}),
			...(cell.borders ? { borders: cell.borders } : {}),
			...(cell.mergeEdges ? { mergeEdges: cell.mergeEdges } : {}),
			...(cell.verticalMerge === 'continue' ? { mergeContinuation: true as const } : {}),
			...(cell.mergeOriginId ? { mergeOriginId: cell.mergeOriginId } : {}),
			...(cell.shading ? { shading: cell.shading } : {}),
			...(cell.verticalAlign ? { verticalAlign: cell.verticalAlign } : {}),
			...(cell.rowSpan
				? {
						mergeRows: cell.rowSpan,
						mergeEnd: { spaceAfterPx: trailingPx, marginPx: padding.bottom },
					}
				: {}),
		});
		x = (cell.xPx ?? x) + widthPx;
		return {
			heightPx,
			boxes: content.boxes,
			tables: content.tables ?? [],
			trailingPx,
			padding: { top: padding.top, bottom: padding.bottom },
		};
	});
	// The text of a vertically merged cell is sized with the rows it spans, not with its first row.
	// Without an authored minimum height, the cells a merge continues into do not size their row
	// either (M-131: an empty 11 pt paragraph with 8 pt after left in a continued cell; Word's row
	// holds only its other cell). A minimum-height row keeps their metrics (#843).
	const content = Math.max(
		0,
		...laidOut.map((cell, index) =>
			(row.cells[index]?.rowSpan ?? 1) > 1 ||
			(!rowMinHeight && row.cells[index]?.verticalMerge === 'continue')
				? 0
				: cell.heightPx,
		),
	);
	// Word reserves the row's largest cell margins and its widest top edge around the minimum.
	// Without the border frame model the text is still set below each cell's top edge
	// (`wordCellInsets`), and the minimum, measured between the strokes, sits below the widest one.
	const cellTopBorder = Math.max(
		0,
		...row.cells.map((cell) => reservedBorderPx(cell.borders?.top)),
	);
	const ownMinimumHeightPx = rowMinHeight
		? rowMinHeight +
			topMargin +
			bottomMargin +
			(frameBorders ? Math.max(topBorder, row.mergedRowMark?.topBorderPx ?? 0) : cellTopBorder)
		: 0;
	const minimumHeightPx = Math.max(row.mergedMinimumHeightPx ?? 0, ownMinimumHeightPx);
	// MS-OI29500 §2.1.180: Word adds the largest bottom cell padding to an exact height.
	const heightPx =
		exactHeightPx === undefined ? Math.max(content, minimumHeightPx) : exactHeightPx + bottomMargin;
	if (frameBorders && exactHeightPx === undefined)
		for (const cell of geometry) cell.alignmentHeightPx = heightPx;
	const trailing = laidOut.map((cell) => cell.trailingPx);
	return {
		heightPx,
		...(minimumHeightPx ? { minimumHeightPx } : {}),
		...(minimumHeightPx > ownMinimumHeightPx
			? {
					mergedMinimum: true as const,
					own: {
						minimumHeightPx: ownMinimumHeightPx,
						heightPx: Math.max(content, ownMinimumHeightPx),
					},
				}
			: {}),
		cells: laidOut.map((cell) => cell.boxes),
		geometry,
		...(rotatedCells ? { rotatedCells } : {}),
		...(trailing.some((px) => px > 0) ? { trailingPx: trailing } : {}),
		...(laidOut.some((cell) => cell.tables.length)
			? { cellTables: laidOut.map((cell) => cell.tables) }
			: {}),
		cellPadding: laidOut.map((cell) => cell.padding),
		...(bottomMargin ? { marginBottomPx: bottomMargin } : {}),
	};
}

export { splitRowAtHeight, type RowSplit } from './table-row-split';
