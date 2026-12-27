// `ooxml-core/office-object`: the Office files that live inside other Office files. Creates a new
// one with the format's own writer, and draws the picture its container shows of it. DOM-free, and
// shared by Word, Excel and PowerPoint. The entry is small: each format is loaded when an object of
// it is first created or drawn.
import type { OfficeObjectKind } from './types';
import type { OfficeObjectPicture } from './svg';

export { createOfficeObject } from './create';
export { officeObjectIcon } from './icon';
export type { OfficeObjectPicture } from './svg';
export { embeddedInDocument } from './word-source';
export { OFFICE_OBJECT_KINDS, officeObjectFormat, type OfficeObjectKind } from './types';

export interface OfficeObjectPictureOptions {
	/**
	 * The width of cell text in CSS pixels, from the canvas of a host that has one. It decides which
	 * numbers fit their column and where text wraps; without it the widths are estimated.
	 */
	measureText?: (
		text: string,
		font: { family: string; sizePx: number; bold: boolean; italic: boolean },
	) => number;
}

/**
 * The content an object shows in its container, as Office shows it: the first page of a document
 * between its margins, the used cells of a workbook's active sheet, the first slide of a
 * presentation. `undefined` for a drawing, whose renderer needs a browser (`ooxml-ui/visio`).
 */
export async function officeObjectPicture(
	bytes: Uint8Array,
	kind: OfficeObjectKind,
	{ measureText }: OfficeObjectPictureOptions = {},
): Promise<OfficeObjectPicture | undefined> {
	switch (kind) {
		case 'docx':
			return (await import('./page-picture')).pagePicture(bytes);
		case 'xlsx':
			return (await import('./sheet-picture')).sheetPicture(bytes, measureText);
		case 'pptx':
			return (await import('./slide-picture')).slidePicture(bytes);
		case 'vsdx':
			return undefined;
	}
}

/**
 * The object to store after an edit. A workbook that showed all its cells is made to show the ones
 * that were added; every other object is stored as it was saved.
 */
export async function officeObjectAfterEdit(
	before: Uint8Array,
	after: Uint8Array,
	kind: OfficeObjectKind,
): Promise<Uint8Array> {
	return kind === 'xlsx' ? (await import('./sheet-picture')).sheetAfterEdit(before, after) : after;
}
