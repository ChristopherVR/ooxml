// Makes the cells of an open sheet those of a newer version of it, writing only the cells that
// differ. A cell keeps its object unless its content changed.
import { deleteCell, isSpilledCell, putCell } from '../cells';
import type { Cell, Worksheet } from '../model';
import { alike } from './live-alike';
import type { TouchedSheet } from './live-touched';

export interface CellUpdate {
	/** The open workbook's id of a format of the newer one. */
	styleOf: (id: number | undefined) => number | undefined;
	/** Whether two formats of the open workbook look alike. */
	sameStyle: (a: number | undefined, b: number | undefined) => boolean;
	/** The formula as the rows and columns others inserted or deleted leave it. */
	follow: (formula: string, sheet: Worksheet) => string;
	touched: TouchedSheet;
	/** A cell whose content changed, so what depends on it is calculated again. */
	changed: (row: number, col: number, formula: string | undefined) => void;
}

/** What of a formula is kept beside its text and result. */
const NOTES = ['arrayRange', 'dynamicArray', 'cellMetadata', 'valueMetadata'] as const;

function sameContent(a: Cell, b: Cell): boolean {
	return (
		alike(a.value, b.value) &&
		a.formula === b.formula &&
		a.valueMetadata === b.valueMetadata &&
		a.cellMetadata === b.cellMetadata &&
		alike(a.arrayRange, b.arrayRange) &&
		alike(a.richText, b.richText) &&
		alike(a.phonetic, b.phonetic) &&
		alike(a.inCellPicture, b.inCellPicture)
	);
}

/** Whether both hold the same formula, whatever its result is now. */
function sameFormula(open: Cell, next: Cell, sheet: Worksheet, follow: CellUpdate['follow']) {
	if (open.formula === undefined || next.formula === undefined) return false;
	if (open.legacyFormula && !next.legacyFormula) return false;
	if (!next.dynamicArray && !alike(open.arrayRange, next.arrayRange)) return false;
	// Read past the shift even when the texts are equal: the same text then reads other cells.
	return follow(open.formula, sheet) === next.formula;
}

function updateCell(
	sheet: Worksheet,
	row: number,
	col: number,
	open: Cell | undefined,
	next: Cell | undefined,
	update: CellUpdate,
): void {
	const { touched, changed } = update;
	const styleId = next && update.styleOf(next.styleId);
	const sameStyle = update.sameStyle(open?.styleId, styleId);
	if (open && next && isSpilledCell(open) && isSpilledCell(next)) {
		// Results of a formula elsewhere: they follow from it.
		if (sameStyle) return;
		if (styleId) open.styleId = styleId;
		else delete open.styleId;
		return touched.cell(row, col);
	}
	if (open && isSpilledCell(open) && (!next || (next.value === null && !next.formula))) {
		if (sameStyle) return;
		if (styleId) open.styleId = styleId;
		else delete open.styleId;
		return touched.cell(row, col);
	}
	if (!next) {
		if (!open) return;
		deleteCell(sheet, row, col);
		// An empty cell that a save leaves out is no change by anybody.
		if (open.value === null && !open.formula && sameStyle) return;
		touched.cell(row, col);
		return changed(row, col, undefined);
	}
	const put = () => {
		const { styleId: _style, ...rest } = next;
		putCell(sheet, row, col, styleId ? { ...rest, styleId } : rest);
	};
	if (!open) {
		put();
		if (isSpilledCell(next) || (next.value === null && !next.formula && !styleId)) return;
		touched.cell(row, col);
		return changed(row, col, next.formula);
	}
	if (sameFormula(open, next, sheet, update.follow)) {
		open.formula = next.formula!;
		// A combined file leaves results out: the one here holds until a cell it reads changes.
		if (next.value !== null) open.value = next.value;
		const [to, from] = [open as unknown as Record<string, unknown>, next];
		for (const key of NOTES)
			if (from[key] === undefined) delete to[key];
			else to[key] = from[key];
		if (sameStyle) return;
		if (styleId) open.styleId = styleId;
		else delete open.styleId;
		return touched.cell(row, col);
	}
	if (sameContent(open, next) && !open.formula) {
		if (sameStyle) return;
		if (styleId) open.styleId = styleId;
		else delete open.styleId;
		return touched.cell(row, col);
	}
	put();
	touched.cell(row, col);
	changed(row, col, next.formula);
}

/** `sheet` is open; `next` is the same sheet in the newer version. */
export function updateCells(sheet: Worksheet, next: Worksheet, update: CellUpdate): void {
	for (const [row, cells] of [...sheet.rows]) {
		const now = next.rows.get(row);
		for (const [col, cell] of [...cells])
			if (!now?.has(col)) updateCell(sheet, row, col, cell, undefined, update);
	}
	for (const [row, cells] of next.rows) {
		const open = sheet.rows.get(row);
		for (const [col, cell] of cells) updateCell(sheet, row, col, open?.get(col), cell, update);
	}
}
