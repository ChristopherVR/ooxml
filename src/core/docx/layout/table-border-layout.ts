import { reservedBorderPx } from './border-reserve';
import type { LayoutTable, LayoutTableRow } from './input';
import type { NestedFrameProfile } from './nested-frame-profile';
import type { LayoutParagraphBox, LayoutTableBox } from './result';
import type { TextMeasurer } from './measure';
import { layoutRow, type RowLayout } from './table-layout';
import type { DrawingSizePage } from './float-relative-size';
import { layoutSpacedRow } from './table-cell-spacing';
/**
 * Single vertical rules alone straddle their gridline too (Word 16, mode 15). Other styles keep the
 * painters' own geometry: a double drawn as a frame edge here would move off Word's.
 */
function solidVerticalRules(row: LayoutTableRow): boolean {
	const sides = row.cells.flatMap((cell) => [cell.borders?.left, cell.borders?.right]);
	const present = sides.filter((side) => side !== undefined);
	return present.length > 0 && present.every((side) => side.style === 'solid');
}
/** Native row heights include the top edge; the physical fragment also reserves its last bottom. */
export function layoutBorderedRow(
	row: LayoutTableRow,
	width: number,
	measurer: TextMeasurer,
	note: (message: string) => void,
	profile: NestedFrameProfile | undefined,
	remaining?: LayoutParagraphBox[][],
	physicalFragments?: boolean,
	drawingSizePage?: DrawingSizePage,
): RowLayout {
	const { cellSpacing } = row;
	if (cellSpacing)
		return layoutSpacedRow(
			{ ...row, cellSpacing },
			width,
			measurer,
			note,
			remaining,
			undefined,
			physicalFragments,
			drawingSizePage,
		);
	const reserved =
		profile !== undefined &&
		(profile.leftPx > 0 ||
			profile.rightPx > 0 ||
			profile.bottomPx > 0 ||
			row.cells.some((cell) => cell.borders?.top || cell.borders?.bottom) ||
			solidVerticalRules(row));
	const layout = layoutRow(
		row,
		width,
		measurer,
		note,
		remaining,
		undefined,
		reserved,
		profile?.leftPx,
		physicalFragments,
		drawingSizePage,
	);
	if (!reserved) return layout;
	const bottom = Math.max(
		0,
		...layout.geometry.map((cell) => reservedBorderPx(cell.borders?.bottom)),
	);
	return {
		...layout,
		heightPx: layout.heightPx + bottom,
		...(layout.minimumHeightPx ? { minimumHeightPx: layout.minimumHeightPx + bottom } : {}),
		...(layout.own
			? {
					own: {
						minimumHeightPx: layout.own.minimumHeightPx && layout.own.minimumHeightPx + bottom,
						heightPx: layout.own.heightPx + bottom,
					},
				}
			: {}),
		borderBottomPx: bottom,
		cellPadding:
			layout.cellPadding?.map((padding) => ({ ...padding, bottom: padding.bottom + bottom })) ?? [],
	};
}

/** Share a horizontal stroke with the next row, retaining it when a fragment is flushed. */
export class TableFragmentBorders {
	private bottom = 0;
	private included = true;
	record(bottom: number | undefined): void {
		this.bottom = bottom ?? 0;
		this.included = true;
	}
	remove(row: import('./result').LayoutTableRowBox | undefined): number {
		if (!row || !this.included) return 0;
		row.heightPx -= this.bottom;
		this.included = false;
		return -this.bottom;
	}
	restore(row: import('./result').LayoutTableRowBox | undefined): number {
		if (!row || this.included) return 0;
		row.heightPx += this.bottom;
		this.included = true;
		return this.bottom;
	}
}

/** A continued float shows its outside rule even where the logical row had no inside rule. */
export function restoreFloatingEdges(
	fragment: LayoutTableBox,
	table: LayoutTable,
	continuesFromPreviousPage: boolean,
	continuesOnNextPage: boolean,
): LayoutTableBox {
	const first = fragment.rows[0]?.geometry;
	const last = fragment.rows.at(-1)?.geometry;
	const sourceTop = table.rows[0]?.cells;
	const sourceBottom = table.rows.at(-1)?.cells;
	const top =
		continuesFromPreviousPage &&
		first?.length === sourceTop?.length &&
		first?.every((cell) => cell.borderInsetsReserved && !cell.borders?.top)
			? sourceTop?.map((cell) => cell.borders?.top)
			: undefined;
	const bottom =
		continuesOnNextPage &&
		last?.length === sourceBottom?.length &&
		last?.every((cell) => cell.borderInsetsReserved && !cell.borders?.bottom)
			? sourceBottom?.map((cell) => cell.borders?.bottom)
			: undefined;
	const topPx = Math.max(0, ...(top ?? []).map(reservedBorderPx));
	const bottomPx = Math.max(0, ...(bottom ?? []).map(reservedBorderPx));
	if (!(topPx || bottomPx)) return fragment;
	return {
		...fragment,
		heightPx: fragment.heightPx + topPx + bottomPx,
		rows: fragment.rows.map((row, index) => {
			const firstRow = index === 0;
			const lastRow = index === fragment.rows.length - 1;
			const inset = firstRow ? topPx : 0;
			const addedHeight = inset + (lastRow ? bottomPx : 0);
			return {
				...row,
				yPx: row.yPx + (firstRow ? 0 : topPx),
				heightPx: row.heightPx + addedHeight,
				...(inset && {
					cells: row.cells.map((cell) =>
						cell.map((paragraph) => ({ ...paragraph, yPx: paragraph.yPx + inset })),
					),
					...(row.cellTables && {
						cellTables: row.cellTables.map((cell) =>
							cell.map((nested) => ({ ...nested, yPx: nested.yPx + inset })),
						),
					}),
				}),
				...(addedHeight &&
					row.geometry && {
						geometry: row.geometry.map((cell, column) => ({
							...cell,
							contentHeightPx: cell.contentHeightPx + addedHeight,
							...(cell.alignmentHeightPx === undefined
								? {}
								: { alignmentHeightPx: cell.alignmentHeightPx + addedHeight }),
							borders: {
								...cell.borders,
								...(firstRow && top?.[column] ? { top: top[column] } : {}),
								...(lastRow && bottom?.[column] ? { bottom: bottom[column] } : {}),
							},
						})),
					}),
			};
		}),
	};
}
