import type { LayoutCellPadding, LayoutTableCell } from './input';
import type { TextMeasurer } from './measure';
import type {
	LayoutCellGeometry,
	LayoutParagraphBox,
	LayoutTableRowBox,
	LayoutTurnedText,
} from './result';
import { stackParagraphs } from './table-layout';

export interface RotatedTableCell {
	cell: LayoutTableCell;
	rotation: 90 | 270;
	padding: LayoutCellPadding;
}

/** Lay a cell's paragraphs along its height, stacked across its width. */
function turnCellText(
	{ cell, rotation, padding }: RotatedTableCell,
	widthPx: number,
	cellHeightPx: number,
	measurer: TextMeasurer,
	note: (message: string) => void,
): LayoutTurnedText {
	const lengthPx = Math.max(1, cellHeightPx - padding.top - padding.bottom);
	const depthPx = Math.max(0, widthPx - padding.left - padding.right);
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
	return {
		rotation: {
			degrees: rotation,
			xPx: down ? widthPx - padding.right - offset : padding.left + offset,
			yPx: down ? padding.top : cellHeightPx - padding.bottom,
			lengthPx,
			cellHeightPx,
		},
		boxes: content.boxes,
	};
}

/** The height of a cell with the rows its vertical merge covers here. */
function cellHeight(
	rows: readonly LayoutTableRowBox[],
	index: number,
	geometry: LayoutCellGeometry,
): number {
	if (geometry.box) return geometry.box.mergedHeightPx ?? geometry.box.heightPx;
	const row = rows[index]!;
	const last = rows[Math.min(index + (geometry.mergeRows ?? 1) - 1, rows.length - 1)] ?? row;
	return last.yPx + last.heightPx - row.yPx;
}

/** Lays turned text out again for another height of its cell. Results are plain data, so kept here. */
const refits = new WeakMap<LayoutTurnedText, (cellHeightPx: number) => LayoutTurnedText>();

/** Fits the turned text of a merged cell into the part of the cell that a page cut leaves it. */
export function fitTurnedBox(box: LayoutParagraphBox, bottomPx: number): LayoutParagraphBox {
	const turned = box.turnedText;
	const heightPx = bottomPx - box.yPx;
	if (!turned || heightPx <= 0 || turned.rotation.cellHeightPx <= heightPx) return box;
	const fitted = refits.get(turned)?.(heightPx);
	return fitted ? { ...box, turnedText: fitted } : box;
}

/**
 * The turned cells of a nested table, one box for each. The text of a nested table is laid with the
 * paragraphs of the cell around it, where page cuts fall between lines: a turned cell goes in as
 * one line as tall as its first row, so that row stays whole. A page may end between the rows of a
 * merged cell (`fitTurnedBox`).
 */
export function nestedTurnedCells(
	rows: readonly LayoutTableRowBox[],
	rotatedCells: ReadonlyMap<number, ReadonlyMap<number, RotatedTableCell>>,
	xPx: number,
	yPx: number,
	measurer: TextMeasurer,
	note: (message: string) => void,
	/** Paragraphs a continuation still has to place; the text of other cells is already placed. */
	starts?: ReadonlyMap<string, unknown>,
): LayoutParagraphBox[] {
	const boxes: LayoutParagraphBox[] = [];
	for (const [index, cells] of rotatedCells)
		for (const [cellIndex, rotated] of cells) {
			const row = rows[index];
			const geometry = row?.geometry?.[cellIndex];
			const first = rotated.cell.paragraphs[0];
			if (!row || !geometry || !first || (starts && !starts.has(first.id))) continue;
			const heightPx = geometry.box?.mergedHeightPx ?? geometry.box?.heightPx ?? row.heightPx;
			const turn = (cellHeightPx: number): LayoutTurnedText => {
				const turned = turnCellText(rotated, geometry.widthPx, cellHeightPx, measurer, note);
				refits.set(turned, turn);
				return turned;
			};
			boxes.push({
				kind: 'paragraph',
				blockId: first.id,
				xPx: xPx + geometry.xPx,
				yPx: yPx + row.yPx + (geometry.box?.topPx ?? 0),
				widthPx: geometry.widthPx,
				heightPx,
				nested: true,
				lines: [{ yPx: 0, heightPx, fragments: [], sourceStart: 0, sourceEnd: 0 }],
				turnedText: turn(cellHeight(rows, index, geometry)),
			});
		}
	return boxes;
}

/** Flow sideways once the horizontal grid and its physical page cut have been placed. */
export function placeRotatedTableCells(
	rows: LayoutTableRowBox[],
	rotatedCells: WeakMap<LayoutTableRowBox, ReadonlyMap<number, RotatedTableCell>>,
	measurer: TextMeasurer,
	note: (message: string) => void,
): void {
	for (const [index, row] of rows.entries()) {
		for (const [cellIndex, rotated] of rotatedCells.get(row) ?? []) {
			const geometry = row.geometry?.[cellIndex];
			if (!geometry) continue;
			const turned = turnCellText(
				rotated,
				geometry.widthPx,
				cellHeight(rows, index, geometry),
				measurer,
				note,
			);
			geometry.textRotation = geometry.box
				? { ...turned.rotation, yPx: turned.rotation.yPx + geometry.box.topPx }
				: turned.rotation;
			row.cells[cellIndex] = turned.boxes;
		}
	}
}
