import { snapshotVisioMasterFormat, type VisioMasterFormat } from './master-format-snapshot';
import { fail } from './package-common';

/**
 * Edit Master on a master of the drawing's Document Stencil: its default text, size, fill, line
 * and text formatting change in the master, and every instance on every page shows the change
 * where it inherits the cell. A resize follows the ordinary geometry and glue transaction,
 * then restores inheritance on just the dimensions supplied by the master.
 */
export interface VisioDocumentMasterEdit {
	type: 'edit-document-master';
	/** The page the edit is made from; the master belongs to the whole drawing. */
	pageId: string;
	masterId: string;
	/** The master's own shape ID. Omit for the top-level shape. */
	shapeId?: string;
	format: VisioMasterFormat;
}

export const isVisioDocumentMasterEdit = (edit: {
	type: string;
}): edit is VisioDocumentMasterEdit => edit.type === 'edit-document-master';

export function snapshotDocumentMasterEdit(edit: VisioDocumentMasterEdit): VisioDocumentMasterEdit {
	if (typeof edit.pageId !== 'string' || !edit.pageId || edit.pageId.length > 256)
		fail('INVALID_EDIT', 'Invalid edit target.');
	if (typeof edit.masterId !== 'string' || !/^(0|[1-9]\d{0,9})$/.test(edit.masterId))
		fail('INVALID_EDIT', 'Master IDs must be canonical unsigned integers.');
	if (
		edit.shapeId !== undefined &&
		(typeof edit.shapeId !== 'string' || !/^(0|[1-9]\d{0,9})$/.test(edit.shapeId))
	)
		fail('INVALID_EDIT', 'Invalid edit target.');
	return {
		type: 'edit-document-master',
		pageId: edit.pageId,
		masterId: edit.masterId,
		...(edit.shapeId !== undefined ? { shapeId: edit.shapeId } : {}),
		format: snapshotVisioMasterFormat(edit.format),
	};
}
