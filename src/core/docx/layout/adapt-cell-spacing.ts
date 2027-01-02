// What a table with cell spacing gives each of its rows for layout (see table-cell-spacing.ts).
import type { DocumentModel, TableBorders } from '../index';
import type { Twips } from '../units';
import { twipsToPixels } from '../index';
import { resolveCellVisuals } from '../table-visuals';
import { border } from './adapt-table';
import { reservedBorderPx, sideEdgePx } from './border-reserve';
import type {
	LayoutBorder,
	LayoutCellBorders,
	LayoutRowSpacing,
	LayoutTableCell,
	LayoutTableRow,
} from './input';

type VisualsInput = Parameters<typeof resolveCellVisuals>;

/**
 * The borders that a cell with spacing around it has at the edges of its table when it is resolved
 * as one without: its own, else the table's (`LayoutTableCell.edgePx`).
 */
export function tableEdgePx(
	table: VisualsInput[0],
	cell: VisualsInput[1],
	place: { row: number; rowCount: number; first: boolean; last: boolean },
	styles: VisualsInput[3],
	theme: VisualsInput[4],
	tableStyle: VisualsInput[5],
): LayoutTableCell['edgePx'] {
	const { row, rowCount, first, last } = place;
	if (!first && !last && row > 0 && row < rowCount - 1) return undefined;
	const { borders } = resolveCellVisuals(
		table,
		cell,
		{
			row,
			lastRow: row,
			column: first ? 0 : 1,
			lastColumn: last ? 2 : 1,
			rowCount,
			columnCount: 3,
		},
		styles,
		theme,
		tableStyle,
	);
	if (!borders) return undefined;
	const level = (side: 'top' | 'bottom') =>
		reservedBorderPx(border(borders[side], theme, true, true));
	const upright = (side: 'left' | 'right') => border(borders[side], theme, true)?.widthPx ?? 0;
	return {
		...(row === 0 ? { top: level('top') } : {}),
		...(row === rowCount - 1 ? { bottom: level('bottom') } : {}),
		...(first ? { left: upright('left') } : {}),
		...(last ? { right: upright('right') } : {}),
	};
}

/** Gives the rows with cell spacing their space, the table's borders around them and its shading. */
export function addRowSpacing(
	rows: LayoutTableRow[],
	spacing: readonly (Twips | undefined)[],
	shading: string | undefined,
	theme: DocumentModel['theme'],
	/** The table borders a row takes: its exceptions', the table's or the style's. */
	bordersOf: (row: number) => TableBorders | undefined,
): void {
	const edges = rows.map((_, index): LayoutCellBorders | undefined => {
		if (spacing[index] === undefined) return undefined;
		const borders = bordersOf(index);
		const top = border(borders?.top, theme, true, true);
		const bottom = border(borders?.bottom, theme, true, true);
		const left = border(borders?.left, theme, true);
		const right = border(borders?.right, theme, true);
		return {
			...(top ? { top } : {}),
			...(bottom ? { bottom } : {}),
			...(left ? { left } : {}),
			...(right ? { right } : {}),
		};
	});
	const edgeInsetPx = sideEdgePx(rows[0]?.cells[0], 'left') / 2;
	const widestBottom = (row: LayoutTableRow | undefined) =>
		row?.cells.reduce<LayoutBorder | undefined>((widest, { borders }) => {
			const bottom = borders?.bottom;
			return bottom && reservedBorderPx(bottom) > reservedBorderPx(widest) ? bottom : widest;
		}, undefined);
	rows.forEach((row, index) => {
		const own = spacing[index];
		if (own === undefined) return;
		const afterPlain = index > 0 && spacing[index - 1] === undefined;
		const topEdge = afterPlain ? widestBottom(rows[index - 1]) : undefined;
		const outline = edges[index]!;
		const cellSpacing: LayoutRowSpacing = {
			px: twipsToPixels(own),
			...(index === 0 ? { first: true as const } : {}),
			...(index === rows.length - 1 ? { last: true as const } : {}),
			...(spacing[index + 1] !== undefined ? { joinsNext: true as const } : {}),
			...(afterPlain ? { afterPlain: true as const } : {}),
			...(topEdge ? { topEdge } : {}),
			edgeInsetPx,
			...(Object.keys(outline).length ? { outline } : {}),
			...(shading ? { shading } : {}),
		};
		row.cellSpacing = cellSpacing;
	});
}

/**
 * What a floating table of an older document has outside its text, which stands at the table's
 * position (Word 16): half the border of its first row's outer cell and the margin, or the whole
 * border when it is wider; with cell spacing the margin, the gap and both borders.
 */
export function outsideText(
	margins: { left: number; right: number } | undefined,
	{ cells, cellSpacing }: LayoutTableRow,
): { left: number; right: number } {
	const outside = (side: 'left' | 'right') => {
		const border = sideEdgePx(side === 'left' ? cells[0] : cells.at(-1), side);
		const margin = margins?.[side] ?? 0;
		return cellSpacing
			? margin + 2 * cellSpacing.px + 1.5 * border
			: border / 2 + Math.max(margin, border / 2);
	};
	return { left: outside('left'), right: outside('right') };
}
