import { reservedBorderPx } from './border-reserve';
import type { LayoutTableCell, LayoutTableRow } from './input';
import type { TextMeasurer } from './measure';
import type { LayoutTableRowBox } from './result';
import {
	hidesVerticalMergeContinuation,
	hidesVerticalMergeContinuations,
	stackParagraphs,
} from './table-layout';
import { NO_TWIPS } from './units';

function turnsInFragment(
	cell: LayoutTableCell,
	row: LayoutTableRow,
	hidesContinuations: boolean,
): boolean {
	return Boolean(
		cell.textRotation &&
		!(hidesContinuations && hidesVerticalMergeContinuation(row, cell)) &&
		((row.heightPx && (row.heightRule === 'exact' || row.cantSplit)) || (cell.rowSpan ?? 1) > 1) &&
		cell.paragraphs.length &&
		!cell.blocks?.some((block) => block.kind === 'table') &&
		!cell.paragraphs.some((paragraph) => paragraph.floats?.length || paragraph.footnotes?.length),
	);
}

/** Size the row from its other cells and explicit minima before measuring turned text. */
export function deferRotatedCellText(row: LayoutTableRow, source: LayoutTableRow): LayoutTableRow {
	const hidesContinuations = hidesVerticalMergeContinuations(source);
	if (!source.cells.some((cell) => turnsInFragment(cell, source, hidesContinuations))) return row;
	return {
		...row,
		cells: row.cells.map((cell, index) => {
			const original = source.cells[index];
			return original && turnsInFragment(original, source, hidesContinuations)
				? { ...cell, paragraphs: [], blocks: [] }
				: cell;
		}),
	};
}

/** Lay turned paragraphs in the portion of their cell on this page or column. */
export function layOutRotatedCellText(
	rows: readonly LayoutTableRowBox[],
	sources: WeakMap<LayoutTableRowBox, LayoutTableRow>,
	measurer: TextMeasurer,
	note: (message: string) => void,
): void {
	for (const [rowIndex, row] of rows.entries()) {
		const source = sources.get(row);
		if (!source) continue;
		const hidesContinuations = hidesVerticalMergeContinuations(source);
		for (const [cellIndex, cell] of source.cells.entries()) {
			const rotation = cell.textRotation;
			const geometry = row.geometry?.[cellIndex];
			if (!rotation || !geometry || !turnsInFragment(cell, source, hidesContinuations)) continue;
			const lastIndex = Math.min(rowIndex + (cell.rowSpan ?? 1) - 1, rows.length - 1);
			const last = rows[lastIndex] ?? row;
			const { box } = geometry;
			const height = box
				? (box.mergedHeightPx ?? box.heightPx) -
					reservedBorderPx(box.mergedHeightPx ? cell.borders?.bottom : geometry.borders?.bottom)
				: last.yPx + last.heightPx - row.yPx;
			const top = (cell.padding?.top ?? 0) + reservedBorderPx(geometry.borders?.top);
			const bottom = cell.padding?.bottom ?? 0;
			const left = geometry.borders?.left?.widthPx ?? 0;
			const right = geometry.borders?.right?.widthPx ?? 0;
			const widthPx = geometry.widthPx - left - right;
			const heightPx = height - top - bottom;
			if (widthPx <= 0 || heightPx <= 0) continue;
			const paragraphs = cell.paragraphs.map((paragraph, index) => ({
				...paragraph,
				...(index === 0 && paragraph.spacingBeforeAuto ? { spacingBeforeTwips: NO_TWIPS } : {}),
				...(index === cell.paragraphs.length - 1 && paragraph.spacingAfterAuto
					? { spacingAfterTwips: NO_TWIPS }
					: {}),
			}));
			const content = stackParagraphs(
				paragraphs,
				heightPx,
				measurer,
				note,
				0,
				undefined,
				undefined,
				cell.addParagraphSpacing,
			);
			const start = Math.max(
				0,
				geometry.paddingLeftPx - (geometry.borderInsetsReserved ? left : 0),
			);
			const end = Math.max(0, geometry.paddingRightPx - right);
			const free = Math.max(0, widthPx - start - end - content.heightPx);
			const aligned =
				cell.verticalAlign === 'center' ? free / 2 : cell.verticalAlign === 'bottom' ? free : 0;
			const offset = aligned + (rotation === 90 ? end : start);
			row.cells[cellIndex] = offset
				? content.boxes.map((box) => ({ ...box, yPx: box.yPx + offset }))
				: content.boxes;
			geometry.textFrame = {
				xPx: left,
				yPx: top + (geometry.box?.topPx ?? 0),
				widthPx,
				heightPx,
				rotation,
			};
		}
	}
}
