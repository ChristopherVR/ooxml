import {
	previewIsPicture,
	resolvePasteOptions,
	type EditSession,
	type EmbeddedObjectClip,
	type EmbeddedObjectPaste,
	type PasteRequest,
} from 'ooxml-core/xlsx';
import { activeView, sharedPictureAccepted, type EditorContext } from 'ooxml-core/xlsx/ui';
import { LOCAL_PICTURE, warnLocalObject } from './commands/object-sharing';
import { selectedDrawings, setDrawingSelection } from './drawing-selection';
import { objectsLocked } from './grid/drawing-keys';
import { escapeHtml } from './print-cell';

const LOCKED = 'This sheet or workbook is protected.';
/** The browser refused the clipboard, or the objects changed in the meantime. */
export const NOT_CUT = 'The selected objects could not be cut. Try again with Ctrl+X.';

export interface CopiedObjects {
	clip: EmbeddedObjectClip;
	marker: string;
	tsv: string;
	html: string;
}

/**
 * The objects last copied or cut in any editor of this page, so a workbook next to theirs can take
 * them, even after theirs was closed. There is one such copy at a time, of limited size, and it
 * holds no workbook. It goes when an editor of the page copies something else, and with the last
 * editor of the page.
 */
let held: CopiedObjects | undefined;
export const heldObjects = (): CopiedObjects | undefined => held;
export const holdObjects = (copy: CopiedObjects | undefined): void => void (held = copy);

/** The editors on the page. One that only moves to another parent stays in here. */
export const pageEditors = new Set<object>();
export function editorLeft(editor: object): void {
	pageEditors.delete(editor);
	if (!pageEditors.size) held = undefined;
}

/** The selected drawings the reader can see: Page Layout shows none of them as selected. */
const shownSelection = (ctx: EditorContext): number[] =>
	activeView(ctx)?.mode === 'pageLayout' ? [] : selectedDrawings(ctx);

export interface ObjectCopy {
	copied: CopiedObjects;
	/** Of a cut: takes the objects off the sheet, once the clipboard has the marker. */
	remove?: () => boolean;
}

/**
 * Keeps the files and their previews in this page. Only a label and a per-copy marker reach the
 * system clipboard. Undefined when no embedded object is selected.
 */
export function copyObjects(
	ctx: EditorContext,
	session: EditSession,
	cut: boolean,
): ObjectCopy | undefined {
	const indices = shownSelection(ctx);
	const sheet = ctx.activeSheet();
	const ws = session.workbook.sheets[sheet];
	const objects = indices.flatMap((index) => {
		const drawing = ws?.drawings[index];
		return drawing?.kind === 'embeddedObject' ? [drawing] : [];
	});
	if (!ws || !objects.length) return;
	if (objects.length !== indices.length)
		throw new RangeError('Select only embedded objects to copy or cut them together.');
	// As with cells, Cut in a workbook that is only read makes a copy.
	const take = cut && !ctx.readOnly();
	if (take && objectsLocked(ctx)) throw new RangeError(LOCKED);
	const clip = session.copyEmbeddedObjects(sheet, indices);
	const marker = `data-xlsx-object="${crypto.getRandomValues(new Uint32Array(4)).join('-')}"`;
	const tsv = ctx.t('Embedded Object');
	const copied = { clip, marker, tsv, html: `<span ${marker}>${escapeHtml(tsv)}</span>` };
	return take ? { copied, remove } : { copied };

	function remove(): boolean {
		// A later copy took its place, so the files would be nowhere.
		if (held !== copied) return false;
		// A co-author or an undo can have moved or replaced them while the clipboard was written.
		const now = objects.map((object) => ws!.drawings.indexOf(object));
		if (
			ctx.session() !== session ||
			ctx.activeSheet() !== sheet ||
			session.workbook.sheets[sheet] !== ws ||
			now.includes(-1) ||
			objectsLocked(ctx)
		) {
			ctx.toast(ctx.t(NOT_CUT), 'warning');
			return false;
		}
		const selected = selectedDrawings(ctx);
		ctx.selection.set({ drawing: undefined });
		try {
			session.cutEmbeddedObjects(sheet, now);
			return true;
		} catch (error) {
			if (selected.length) setDrawingSelection(ctx, selected);
			ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), 'warning');
			return false;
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
	const selected = shownSelection(ctx).filter((index) => all()[index]);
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
