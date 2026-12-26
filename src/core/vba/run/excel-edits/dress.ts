// Whole formats of cells: a copied or inserted band takes the format of another one.
import type { CellRange } from '../../../xlsx/address';
import { effectiveStyleId } from '../../../xlsx/layout/cell-view';
import type { CellStyle } from '../../../xlsx/model';
import type { StylePatch } from '../../../xlsx/styles';
import type { ExcelSheetEdit } from '../excel-extras';
import { UNSET } from '../excel-font-values';
import { MAX_CELLS, TOO_LARGE, fail, visited, wholeColumns, wholeRows } from './edit';

const cleared = (keys: string) =>
	Object.fromEntries(keys.split(' ').map((key) => [key, UNSET])) as Record<string, never>;
const FONT = cleared('name size bold italic underline strike color vertAlign family scheme');
const BORDER = cleared('left right top bottom diagonal diagonalUp diagonalDown');
const ALIGNMENT = cleared(
	'horizontal vertical wrapText shrinkToFit indent textRotation readingOrder',
);
const PROTECTION = cleared('locked hidden');

/** The change that gives any cell exactly this format. */
export const exactly = (style: CellStyle): StylePatch => ({
	font: { ...FONT, ...style.font },
	fill: style.fill,
	border: { ...BORDER, ...style.border },
	numFmt: style.numFmt,
	alignment: { ...ALIGNMENT, ...style.alignment },
	protection: { ...PROTECTION, ...style.protection },
	cellStyleName: style.cellStyleName,
});

/** Column `col` as a whole has this format. */
export const columnStyle = ({ sheet }: ExcelSheetEdit, col: number): number =>
	sheet.columns.find(({ min, max }) => col >= min && col <= max)?.styleId ?? 0;

/** Gives inserted cells the format of the row (`axis` row) or column beside them. */
export function dress(
	edit: ExcelSheetEdit,
	area: CellRange,
	axis: 'row' | 'col',
	line: number,
): void {
	const { session, index, sheet, book } = edit;
	const apply = (range: CellRange, id: number) =>
		session.applyStyle(index, [range], exactly(book.styles[id] ?? book.styles[0]!));
	if (axis === 'row' && wholeRows(area)) {
		const own = sheet.rowInfo.get(line)?.styleId;
		if (own || sheet.rowInfo.get(area.start.row)?.styleId) apply(area, own ?? 0);
	} else if (axis === 'col' && wholeColumns(area)) {
		const own = columnStyle(edit, line);
		if (own || columnStyle(edit, area.start.col)) apply(area, own);
	}
	const part = visited(edit, area);
	if (!part) return;
	const differs = ({ start, end }: CellRange, id: number) => {
		for (let row = start.row; row <= end.row; row++)
			for (let col = start.col; col <= end.col; col++)
				if (effectiveStyleId(sheet, row, col) !== id) return true;
		return false;
	};
	const { start, end } = part;
	const [first, last] = axis === 'row' ? [start.col, end.col] : [start.row, end.row];
	const styleOf = (at: number) =>
		axis === 'row' ? effectiveStyleId(sheet, line, at) : effectiveStyleId(sheet, at, line);
	if ((end.row - start.row + 1) * (end.col - start.col + 1) > MAX_CELLS) throw fail(TOO_LARGE);
	for (let from = first; from <= last;) {
		const id = styleOf(from);
		let to = from;
		while (to < last && styleOf(to + 1) === id) to++;
		const run: CellRange =
			axis === 'row'
				? { start: { row: start.row, col: from }, end: { row: end.row, col: to } }
				: { start: { row: from, col: start.col }, end: { row: to, col: end.col } };
		// Cells that have it already stay as they are, stored or not.
		if (differs(run, id)) apply(run, id);
		from = to + 1;
	}
}
