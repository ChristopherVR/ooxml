import {
	previewIsPicture,
	resolvePasteOptions,
	type EditSession,
	type EmbeddedObjectClip,
	type EmbeddedObjectPaste,
	type PasteRequest,
} from 'ooxml-core/xlsx';
import { sharedPictureAccepted, type EditorContext } from 'ooxml-core/xlsx/ui';
import { LOCAL_PICTURE, warnLocalObject } from './commands/object-sharing';
import { selectedDrawings, setDrawingSelection } from './drawing-selection';
import { objectsLocked } from './grid/drawing-keys';
import { escapeHtml } from './print-cell';

const LOCKED = 'This sheet or workbook is protected.';

export interface CopiedObjects {
	clip: EmbeddedObjectClip;
	marker: string;
	tsv: string;
	html: string;
}

/**
 * The objects last copied or cut in any editor of this page, so a workbook next to theirs can take
 * them, even after theirs was closed. There is one such copy at a time, of limited size, and it
 * holds no workbook. It goes when an editor of the page copies something else.
 */
let held: CopiedObjects | undefined;
export const heldObjects = (): CopiedObjects | undefined => held;
export const holdObjects = (copy: CopiedObjects | undefined): void => void (held = copy);

/**
 * Keeps the files and their previews in this page. Only a label and a per-copy marker reach the
 * system clipboard. Undefined when no embedded object is selected.
 */
export function copyObjects(
	ctx: EditorContext,
	session: EditSession,
	cut: boolean,
): CopiedObjects | undefined {
	const indices = selectedDrawings(ctx);
	const sheet = ctx.activeSheet();
	const drawings = session.workbook.sheets[sheet]?.drawings;
	const objects = indices.filter((i) => drawings?.[i]?.kind === 'embeddedObject');
	if (!objects.length) return;
	if (objects.length !== indices.length)
		throw new RangeError('Select only embedded objects to copy or cut them together.');
	const clip =
		// As with cells, Cut in a workbook that is only read makes a copy.
		cut && !ctx.readOnly() ? cutObjects() : session.copyEmbeddedObjects(sheet, objects);
	const marker = `data-xlsx-object="${crypto.getRandomValues(new Uint32Array(4)).join('-')}"`;
	const tsv = ctx.t('Embedded Object');
	return { clip, marker, tsv, html: `<span ${marker}>${escapeHtml(tsv)}</span>` };

	function cutObjects(): EmbeddedObjectClip {
		if (objectsLocked(ctx)) throw new RangeError(LOCKED);
		ctx.selection.set({ drawing: undefined });
		try {
			return session.cutEmbeddedObjects(sheet, objects);
		} catch (error) {
			setDrawingSelection(ctx, indices);
			throw error;
		}
	}
}

export const pastesAsPicture = ({ clip }: CopiedObjects): boolean =>
	clip.every(({ object }) => previewIsPicture(object.previewContentType));

/** Pastes at the active cell, or beside the selected drawings. A refusal keeps the copy. */
export function pasteObjects(
	ctx: EditorContext,
	{ clip }: CopiedObjects,
	request: PasteRequest = 'all',
	as: EmbeddedObjectPaste = 'object',
): boolean {
	const session = ctx.session();
	if (!session || ctx.readOnly()) return false;
	if (objectsLocked(ctx)) {
		ctx.toast(ctx.t(LOCKED), 'warning');
		return false;
	}
	const { mode, operation, transpose, skipBlanks } = resolvePasteOptions(request);
	if (mode !== 'all' || operation !== 'none' || transpose || skipBlanks) {
		ctx.toast(ctx.t('The clipboard holds an embedded object. Use Paste or Paste Special.'), 'info');
		return false;
	}
	const sheet = ctx.activeSheet();
	const all = () => session.workbook.sheets[sheet]?.drawings ?? [];
	const selected = selectedDrawings(ctx).filter((index) => all()[index]);
	try {
		const pasted = session.pasteEmbeddedObjects(
			sheet,
			selected.length ? { drawings: selected } : ctx.selection.get().active,
			clip,
			as,
		);
		if (as === 'object')
			pasted.some((index) => {
				const object = all()[index];
				return object?.kind === 'embeddedObject' && warnLocalObject(ctx, object);
			});
		else if (
			ctx.isCollaborating?.() &&
			clip.some((item) => !sharedPictureAccepted(item.preview, item.object.previewContentType))
		)
			ctx.toast(ctx.t(LOCAL_PICTURE), 'warning');
		setDrawingSelection(ctx, pasted);
		return true;
	} catch (error) {
		ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), 'warning');
		return false;
	}
}
