import { fail } from './package-common';

/** The sections a row can be added to by hand; other rows come with a drawing command. */
export const VISIO_SHEET_ROW_SECTIONS = [
	'User',
	'Property',
	'Scratch',
	'Actions',
	'Hyperlink',
	'Controls',
	'Connections',
] as const;
export type VisioSheetRowSection = (typeof VISIO_SHEET_ROW_SECTIONS)[number];

/** Whose sheet: a shape on a page, the page itself, or the drawing when `pageId` is left out. */
interface SheetRowTarget {
	pageId?: string;
	shapeId?: string;
}

/** Add a row at the end of a ShapeSheet section, and the section when there is none. */
export interface VisioInsertSheetRowEdit extends SheetRowTarget {
	type: 'insert-sheet-row';
	section: VisioSheetRowSection;
	/** What formulas call the row; Visio's `Row_1` and so on when left out. */
	name?: string;
}

/** Remove a row that no formula reads. */
export interface VisioDeleteSheetRowEdit extends SheetRowTarget {
	type: 'delete-sheet-row';
	/** A cell of the row, as a formula names it: `User.Cost`, `Scratch.X2`. */
	cell: string;
}

/** Give one ShapeSheet cell of the drawing itself a value, a text or a formula of its own cells. */
export interface VisioDocumentCellEdit {
	type: 'set-document-cell';
	cell: string;
	formula: string;
}

export type VisioSheetRowEdit = VisioInsertSheetRowEdit | VisioDeleteSheetRowEdit;

/** A row of a page or of the drawing itself. */
export type VisioStoredRowEdit = VisioSheetRowEdit & { shapeId?: never };
/** A row of a shape on a page. */
export type VisioShapeRowEdit = VisioSheetRowEdit & { pageId: string; shapeId: string };

export const isVisioShapeRowEdit = (edit: { type: string }): edit is VisioShapeRowEdit =>
	isVisioSheetRowEdit(edit) && edit.shapeId !== undefined;

export const isVisioSheetRowEdit = (edit: { type: string }): edit is VisioSheetRowEdit =>
	edit.type === 'insert-sheet-row' || edit.type === 'delete-sheet-row';

export function snapshotSheetRowEdit<Edit extends VisioSheetRowEdit>(edit: Edit): Edit {
	return copyRowEdit(edit) as Edit;
}

function copyRowEdit(edit: VisioSheetRowEdit): VisioSheetRowEdit {
	const { pageId, shapeId } = edit;
	if (pageId !== undefined && (typeof pageId !== 'string' || !pageId || pageId.length > 256))
		fail('INVALID_EDIT', 'Invalid edit target.');
	if (
		shapeId !== undefined &&
		(pageId === undefined || typeof shapeId !== 'string' || !/^[1-9]\d{0,9}$/.test(shapeId))
	)
		fail('INVALID_EDIT', 'ShapeSheet shape IDs require canonical positive unsigned integers.');
	const target = {
		...(pageId === undefined ? {} : { pageId }),
		...(shapeId === undefined ? {} : { shapeId }),
	};
	if (edit.type === 'delete-sheet-row') {
		if (typeof edit.cell !== 'string' || !/^[A-Za-z][\w.]{0,255}$/.test(edit.cell))
			fail('INVALID_EDIT', 'Invalid ShapeSheet cell name.');
		return { type: edit.type, ...target, cell: edit.cell };
	}
	if (!VISIO_SHEET_ROW_SECTIONS.includes(edit.section))
		fail('INVALID_EDIT', 'Rows cannot be added to this section here.');
	const { name } = edit;
	if (name === undefined) return { type: edit.type, ...target, section: edit.section };
	if (['Scratch', 'Connections'].includes(edit.section))
		fail('INVALID_EDIT', 'The rows of this section have numbers, not names.');
	// `Row_2` is how Visio calls a row without a name; the others must read as one in a formula.
	if (
		typeof name !== 'string' ||
		!/^[A-Za-z_]\w{0,63}$/.test(name) ||
		/^(Row_\d+|msv.*)$/i.test(name)
	)
		fail(
			'INVALID_EDIT',
			'Name the row with letters, digits and underscores, starting with a letter.',
		);
	return { type: edit.type, ...target, section: edit.section, name };
}
