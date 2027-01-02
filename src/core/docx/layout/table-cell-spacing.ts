// Rows with cell spacing (`w:tblCellSpacing`), measured in Word 16 (__fixtures__/table-cell-spacing).
// Nothing collapses: each cell is a box of its own with its borders inside it, and the table's
// outer borders go around them all, one gap away. With a spacing of `s` the gap is `2 s`: between
// cells, between rows and next to the table's borders. On every page the table's top border starts
// the fragment and its bottom border ends it; only the table's own first and last row keep the
// whole gap there, any other row half of it.
import { reservedBorderPx, sideEdgePx } from './border-reserve';
import type { LayoutRowSpacing, LayoutTable, LayoutTableRow } from './input';
import type { TextMeasurer } from './measure';
import type { DrawingSizePage } from './float-relative-size';
import type { NestedFrameProfile } from './nested-frame-profile';
import type { LayoutParagraphBox } from './result';
import { layoutRow, type RowLayout } from './table-layout';
import type { TokenPosition } from './text-breaks';

/** The space of a laid-out row around its cells' content, all in pixels. */
export interface RowSpacingLayout {
	source: LayoutRowSpacing;
	/** The table's top and bottom border, which a row next to another spaced one gives up. */
	outlineTopPx: number;
	outlineBottomPx: number;
	/** From the row's edge, with that border, to its cells' boxes. */
	abovePx: number;
	belowPx: number;
	/** The row's widest cell borders: the content of every cell lies between them. */
	borderTopPx: number;
	borderBottomPx: number;
	/** How much less top margin than the row's largest each cell has: its box starts that lower. */
	lowerPx: number[];
	/** The row's outer edges, where the table's side borders are centred. */
	leftPx: number;
	rightPx: number;
}

const widest = (row: LayoutTableRow, side: 'top' | 'bottom') =>
	Math.max(
		0,
		...row.cells.map(
			(cell) =>
				cell.edgePx?.[side] ?? reservedBorderPx(cell.borders?.[side] ?? cell.mergeEdges?.[side]),
		),
	);

/** Room from the row's edge to its outer cell's content, before the cell's own margin. */
export function spacedTextInset(
	row: LayoutTableRow | undefined,
	side: 'left' | 'right' = 'left',
): number | undefined {
	const cell = side === 'left' ? row?.cells[0] : row?.cells.at(-1);
	return row?.cellSpacing && 2 * row.cellSpacing.px + sideEdgePx(cell, side);
}

/** The outer cells' strokes, half of which a table keeps outside its grid as without spacing. */
export function spacedFrameProfile(table: LayoutTable): NestedFrameProfile {
	const cells = table.rows[0]?.cells;
	return {
		leftPx: sideEdgePx(cells?.[0], 'left'),
		rightPx: sideEdgePx(cells?.at(-1), 'right'),
		bottomPx: table.rows.at(-1)?.cellSpacing
			? 0
			: Math.max(
					0,
					...(table.rows.at(-1)?.cells ?? []).map((cell) => reservedBorderPx(cell.borders?.bottom)),
				),
	};
}

/**
 * Lays out a row with cell spacing. Its height covers the space around the cells and both outer
 * borders of the table; `borderBottomPx` is what it shares with the row below, as for other rows.
 */
export function layoutSpacedRow(
	row: LayoutTableRow & { cellSpacing: LayoutRowSpacing },
	width: number,
	measurer: TextMeasurer,
	note: (message: string) => void,
	remaining?: LayoutParagraphBox[][],
	startTokens?: ReadonlyMap<string, TokenPosition>,
	physicalFragments?: boolean,
	drawingSizePage?: DrawingSizePage,
): RowLayout {
	const source = row.cellSpacing;
	const { px, outline } = source;
	const outlineTopPx = source.afterPlain ? 0 : reservedBorderPx(outline?.top);
	const outlineBottomPx = reservedBorderPx(outline?.bottom);
	const abovePx = outlineTopPx + px * (source.first ? 2 : 1);
	const belowPx = outlineBottomPx + px * (source.last ? 2 : 1);
	const borderTopPx = widest(row, 'top');
	const borderBottomPx = widest(row, 'bottom');
	const margins = row.cells.map((cell) => cell.padding?.top ?? 0);
	const margin = Math.max(0, ...margins);
	const count = row.cells.length || 1;
	let columnX = 0;
	let edges: [number, number] | undefined;
	const inner: LayoutTableRow = {
		...row,
		// An exact height starts at the table's top border in the first row, below it in the others.
		...(row.heightRule === 'exact' && row.heightPx && !source.first
			? { heightPx: row.heightPx + outlineTopPx }
			: {}),
		cells: row.cells.map((cell, index) => {
			const x = cell.xPx ?? columnX;
			const span = cell.widthPx ?? width / count;
			columnX = x + span;
			edges = [edges?.[0] ?? x, columnX];
			const { borders, mergeEdges: _edges, edgePx: _table, ...kept } = cell;
			const leftBorder = borders?.left?.widthPx ?? 0;
			const rightBorder = borders?.right?.widthPx ?? 0;
			// The content keeps the room of the table's edge, and the cell's border goes around it.
			const left = px * (index === 0 ? 2 : 1) + sideEdgePx(cell, 'left') - leftBorder;
			const right = px * (index === count - 1 ? 2 : 1) + sideEdgePx(cell, 'right') - rightBorder;
			// With a spacing of 0 the margin is measured from the middle of the left border: the text
			// stands that much further left at both its ends, but not on the border. Any other spacing,
			// of 1 twip too, leaves the whole border out.
			const shared = px ? 0 : Math.min(sideEdgePx(cell, 'left') / 2, cell.padding?.left ?? 0);
			return {
				...kept,
				xPx: x + source.edgeInsetPx + left,
				widthPx: Math.max(1, span - left - right),
				padding: {
					top: (cell.padding?.top ?? 0) + borderTopPx + abovePx,
					bottom: (cell.padding?.bottom ?? 0) + borderBottomPx + belowPx,
					left: (cell.padding?.left ?? 0) + leftBorder - shared,
					right: (cell.padding?.right ?? 0) + rightBorder + shared,
				},
			};
		}),
	};
	const layout = layoutRow(
		inner,
		width,
		measurer,
		note,
		remaining,
		startTokens,
		false,
		undefined,
		physicalFragments,
		drawingSizePage,
	);
	const outside = borderBottomPx + belowPx;
	const exactPx = inner.heightRule === 'exact' ? inner.heightPx : undefined;
	layout.geometry.forEach((geometry, index) => {
		const { borders, mergeEdges, padding } = row.cells[index]!;
		if (borders) geometry.borders = borders;
		if (mergeEdges) geometry.mergeEdges = mergeEdges;
		// The side borders are part of the cell's insets.
		geometry.borderInsetsReserved = true;
		if (exactPx === undefined) geometry.alignmentHeightPx = layout.heightPx;
		else if (geometry.alignmentHeightPx !== undefined)
			geometry.alignmentHeightPx =
				exactPx +
				outside +
				(geometry.contentHeightPx - outside > exactPx ? (padding?.bottom ?? 0) : 0);
	});
	// Turned text is placed in the cell's box once the row's fragment is known.
	for (const [index, rotated] of layout.rotatedCells ?? []) {
		const { padding, borders } = row.cells[index]!;
		rotated.padding = {
			top: (padding?.top ?? 0) + reservedBorderPx(borders?.top),
			bottom: (padding?.bottom ?? 0) + reservedBorderPx(borders?.bottom),
			left: rotated.padding.left,
			right: rotated.padding.right,
		};
	}
	return {
		...layout,
		borderBottomPx: outlineBottomPx + (source.joinsNext ? reservedBorderPx(outline?.top) : 0),
		spacing: {
			source,
			outlineTopPx,
			outlineBottomPx,
			abovePx,
			belowPx,
			borderTopPx,
			borderBottomPx,
			lowerPx: margins.map((own) => margin - own),
			leftPx: (edges?.[0] ?? 0) + source.edgeInsetPx,
			rightPx: (edges?.[1] ?? 0) + source.edgeInsetPx,
		},
	};
}

/** Room below the last line of a merged cell that a fragment closes in this row. */
export const spacedClosingPx = ({ belowPx, borderBottomPx }: RowSpacingLayout): number =>
	belowPx + borderBottomPx;

/** The room a line of a nested spaced table keeps above and below itself at a page cut. */
export function spacedLineInsets(spacing: RowSpacingLayout): { top: number; bottom: number } {
	return { top: spacing.abovePx + spacing.borderTopPx, bottom: spacedClosingPx(spacing) };
}
