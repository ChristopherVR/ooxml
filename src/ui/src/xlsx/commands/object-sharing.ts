import type { EmbeddedDocumentObject, Model3DObject } from 'ooxml-core/xlsx';
import { sharedObjectAccepted, type EditorContext } from 'ooxml-core/xlsx/ui';

export const LOCAL_PICTURE =
	'This picture is only on this device. Collaborators see pictures in PNG, JPEG or GIF up to 4 MB.';

/** Warn once for an insertion or editing session whose object cannot travel. */
export function warnLocalObject(
	ctx: EditorContext,
	object: EmbeddedDocumentObject | Model3DObject,
): boolean {
	const book = ctx.workbook();
	if (!book || !ctx.isCollaborating?.() || sharedObjectAccepted(book, object)) return false;
	ctx.toast(ctx.t('This object is only on this device. Collaborators do not see it.'), 'warning');
	return true;
}
