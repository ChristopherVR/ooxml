import type { LayoutCellPadding, LayoutTableCell } from './input';
import type { TextMeasurer } from './measure';
import type { LayoutTableRowBox } from './result';
import { stackParagraphs } from './table-layout';

export interface RotatedTableCell {
	cell: LayoutTableCell;
	rotation: 90 | 270;
	padding: LayoutCellPadding;
}

/** Flow sideways once the horizontal grid and its physical page cut have been placed. */
export function placeRotatedTableCells(
	rows: LayoutTableRowBox[],
	rotatedCells: WeakMap<LayoutTableRowBox, ReadonlyMap<number, RotatedTableCell>>,
	measurer: TextMeasurer,
	note: (message: string) => void,
): void {
	for (const [index, row] of rows.entries()) {
		for (const [cellIndex, { cell, rotation, padding }] of rotatedCells.get(row) ?? []) {
			const geometry = row.geometry?.[cellIndex];
			if (!geometry) continue;
			const last = rows[Math.min(index + (geometry.mergeRows ?? 1) - 1, rows.length - 1)] ?? row;
			const cellHeightPx = last.yPx + last.heightPx - row.yPx;
			const lengthPx = Math.max(1, cellHeightPx - padding.top - padding.bottom);
			const depthPx = Math.max(0, geometry.widthPx - padding.left - padding.right);
			const content = stackParagraphs(
				cell.paragraphs,
				lengthPx,
				measurer,
				note,
				0,
				undefined,
				undefined,
				!!cell.addParagraphSpacing,
			);
			const remaining = Math.max(0, depthPx - content.heightPx);
			const offset =
				cell.verticalAlign === 'center'
					? remaining / 2
					: cell.verticalAlign === 'bottom'
						? remaining
						: 0;
			const down = rotation === 90;
			geometry.textRotation = {
				degrees: rotation,
				xPx: down ? geometry.widthPx - padding.right - offset : padding.left + offset,
				yPx: down ? padding.top : cellHeightPx - padding.bottom,
				lengthPx,
				cellHeightPx,
			};
			row.cells[cellIndex] = content.boxes;
		}
	}
}
