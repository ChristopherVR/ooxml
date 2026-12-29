import type { VisioDocumentCellEdit } from './edit-sheet-row-commands';
import { fail } from './package-common';

/** Give one ShapeSheet cell of a shape a constant with its unit, or a formula. */
export interface VisioSheetCellEdit {
	type: 'set-sheet-cell';
	pageId: string;
	shapeId: string;
	/** The cell as a formula names it: `Width`, `Geometry1.X2`, `User.Row_1.Value`. */
	cell: string;
	/** `2 in`, `45 deg`, `TRUE` or `Width*0.5`; a leading `=` is accepted. */
	formula: string;
}

/** Give one ShapeSheet cell of a page a value with its unit, or text in quotes. */
export interface VisioPageCellEdit {
	type: 'set-page-cell';
	pageId: string;
	/** The cell as a formula of the page names it: `XGridSpacing`, `User.Row_1.Value`. */
	cell: string;
	/** `0.5 in`, `TRUE` or `"Draft"`; a leading `=` is accepted. */
	formula: string;
}

export const MAX_SHEET_CELL_FORMULA = 4096;

export const isVisioSheetCellEdit = (edit: { type: string }): edit is VisioSheetCellEdit =>
	edit.type === 'set-sheet-cell';

/** Copy and validate a cell edit; the shape, cell and formula are checked when it is applied. */
export function snapshotSheetCellEdit(edit: VisioSheetCellEdit): VisioSheetCellEdit {
	if (typeof edit.shapeId !== 'string' || !/^[1-9]\d{0,9}$/.test(edit.shapeId))
		fail('INVALID_EDIT', 'ShapeSheet shape IDs require canonical positive unsigned integers.');
	return { type: 'set-sheet-cell', shapeId: edit.shapeId, ...typed(edit) };
}

export const snapshotPageCellEdit = (edit: VisioPageCellEdit): VisioPageCellEdit => ({
	type: 'set-page-cell',
	...typed(edit),
});

export const snapshotDocumentCellEdit = (edit: VisioDocumentCellEdit): VisioDocumentCellEdit => {
	const { cell, formula } = typed({ ...edit, pageId: '0' });
	return { type: 'set-document-cell', cell, formula };
};

function typed(edit: { pageId: string; cell: string; formula: string }) {
	if (typeof edit.pageId !== 'string' || !edit.pageId || edit.pageId.length > 256)
		fail('INVALID_EDIT', 'Invalid edit target.');
	if (typeof edit.cell !== 'string' || !/^[A-Za-z][\w.[\]]{0,255}$/.test(edit.cell))
		fail('INVALID_EDIT', 'Invalid ShapeSheet cell name.');
	if (typeof edit.formula !== 'string' || edit.formula.length > MAX_SHEET_CELL_FORMULA)
		fail('INVALID_EDIT', 'The ShapeSheet formula is too long.');
	const formula = edit.formula.trim().replace(/^=\s*/, '');
	if (!formula) fail('INVALID_EDIT', 'Type a value or a formula.');
	return { pageId: edit.pageId, cell: edit.cell, formula };
}
