// What a row with cell spacing draws, for the page views and the PDF export: rows without cell
// spacing keep their painters' own borders.
import { reservedBorderPx } from './border-reserve';
import type { LayoutBorder, LayoutCellBorders } from './input';
import type { LayoutCellGeometry, LayoutTableRowBox } from './result';

/** A filled box or a border, placed from the row's top left corner. */
export interface SpacedRowFill {
	xPx: number;
	yPx: number;
	widthPx: number;
	heightPx: number;
	color: string;
}
export interface SpacedRowRule {
	border: LayoutBorder;
	xPx: number;
	yPx: number;
	lengthPx: number;
	horizontal: boolean;
}

/** The four borders of a box, inside it: those above and below run over its whole width. */
function boxRules(
	borders: LayoutCellBorders,
	xPx: number,
	yPx: number,
	widthPx: number,
	heightPx: number,
): SpacedRowRule[] {
	const { top, right, bottom, left } = borders;
	return [
		...(left ? [{ border: left, xPx, yPx, lengthPx: heightPx, horizontal: false }] : []),
		...(right
			? [
					{
						border: right,
						xPx: xPx + widthPx - right.widthPx,
						yPx,
						lengthPx: heightPx,
						horizontal: false,
					},
				]
			: []),
		...(top ? [{ border: top, xPx, yPx, lengthPx: widthPx, horizontal: true }] : []),
		...(bottom
			? [
					{
						border: bottom,
						xPx,
						yPx: yPx + heightPx - reservedBorderPx(bottom),
						lengthPx: widthPx,
						horizontal: true,
					},
				]
			: []),
	];
}

/** The table's outer edges along a row: its side borders are centred on them. */
export function spacedFrameBox(frame: NonNullable<LayoutTableRowBox['frame']>): {
	xPx: number;
	widthPx: number;
} {
	const left = (frame.borders.left?.widthPx ?? 0) / 2;
	const right = (frame.borders.right?.widthPx ?? 0) / 2;
	return { xPx: frame.xPx - left, widthPx: frame.widthPx + left + right };
}

/** The table's shading along a row, seen between its cells. */
export function spacedFrameFill({ frame, heightPx }: LayoutTableRowBox): SpacedRowFill[] {
	if (!frame?.shading) return [];
	return [{ xPx: frame.xPx, yPx: 0, widthPx: frame.widthPx, heightPx, color: frame.shading }];
}

/** A cell's shading, inside its borders. */
export function spacedCellFill(cell: LayoutCellGeometry): SpacedRowFill[] {
	const { box, shading, borders } = cell;
	if (!box?.heightPx || !shading) return [];
	const left = borders?.left?.widthPx ?? 0;
	const top = reservedBorderPx(borders?.top);
	return [
		{
			xPx: cell.xPx + left,
			yPx: box.topPx + top,
			widthPx: cell.widthPx - left - (borders?.right?.widthPx ?? 0),
			heightPx: box.heightPx - top - reservedBorderPx(borders?.bottom),
			color: shading,
		},
	];
}

/** The table's borders along a row, then those of its cells. */
export function spacedRowRules(row: LayoutTableRowBox): SpacedRowRule[] {
	const { frame } = row;
	if (!frame) return [];
	const { xPx, widthPx } = spacedFrameBox(frame);
	return [
		...boxRules(frame.borders, xPx, 0, widthPx, row.heightPx),
		...(row.geometry ?? []).flatMap((cell) =>
			cell.box?.heightPx && cell.borders
				? boxRules(cell.borders, cell.xPx, cell.box.topPx, cell.widthPx, cell.box.heightPx)
				: [],
		),
	];
}
