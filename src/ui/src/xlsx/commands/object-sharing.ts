import type {
	EmbeddedDocumentObject,
	Model3DObject,
	UnsupportedDrawingObject,
} from 'ooxml-core/xlsx';
import {
	sharedChartExAccepted,
	sharedObjectAccepted,
	type EditorContext,
} from 'ooxml-core/xlsx/ui';

export const LOCAL_PICTURE =
	'This picture is only on this device. Collaborators see pictures in PNG, JPEG or GIF up to 4 MB.';

/** Warn once for an insertion or editing session whose object cannot travel. */
export function warnLocalObject(
	ctx: EditorContext,
	object: EmbeddedDocumentObject | Model3DObject | UnsupportedDrawingObject,
): boolean {
	const book = ctx.workbook();
	if (!book || !ctx.isCollaborating?.()) return false;
	const shared =
		object.kind === 'unsupported'
			? sharedChartExAccepted(book, object)
			: sharedObjectAccepted(book, object);
	if (shared) return false;
	ctx.toast(ctx.t('This object is only on this device. Collaborators do not see it.'), 'warning');
	return true;
}
