import type { EmbeddedDocumentObject } from 'ooxml-core/xlsx';
import { sharedObjectAccepted, type EditorContext } from 'ooxml-core/xlsx/ui';

/** Warn once for an insertion or editing session whose object cannot travel. */
export function warnLocalObject(ctx: EditorContext, object: EmbeddedDocumentObject): boolean {
	const book = ctx.workbook();
	if (!book || !ctx.isCollaborating?.() || sharedObjectAccepted(book, object)) return false;
	ctx.toast(ctx.t('This object is only on this device. Collaborators do not see it.'), 'warning');
	return true;
}
