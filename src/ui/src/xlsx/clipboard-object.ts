import { resolvePasteOptions, type EditSession, type PasteRequest } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { warnLocalObject } from './commands/object-sharing';
import { selectedDrawings, setDrawingSelection } from './drawing-selection';
import { objectsLocked } from './grid/drawing-keys';
import { escapeHtml } from './print-cell';

export interface CopiedObject {
	session: EditSession;
	paste: ReturnType<EditSession['copyEmbeddedObject']>;
	marker: string;
	tsv: string;
	html: string;
}

/** Keep the package and its preview in the session. Only a label and a per-copy marker leave it. */
export function copyObject(
	ctx: EditorContext,
	session: EditSession,
	cut: boolean,
): CopiedObject | undefined {
	const indices = selectedDrawings(ctx);
	const sheet = ctx.activeSheet();
	const drawings = session.workbook.sheets[sheet]?.drawings;
	const index = indices.find((i) => drawings?.[i]?.kind === 'embeddedObject');
	if (index === undefined) return;
	if (cut || indices.length !== 1)
		throw new RangeError('Select one embedded object and use Copy, then Paste.');
	const paste = session.copyEmbeddedObject(sheet, index);
	const marker = `data-xlsx-object="${crypto.getRandomValues(new Uint32Array(4)).join('-')}"`;
	const tsv = ctx.t('Embedded Object');
	return { session, paste, marker, tsv, html: `<span ${marker}>${escapeHtml(tsv)}</span>` };
}

export function pasteObject(
	ctx: EditorContext,
	copy: CopiedObject,
	request: PasteRequest,
): boolean {
	if (copy.session !== ctx.session() || ctx.readOnly()) return false;
	if (objectsLocked(ctx)) {
		ctx.toast(ctx.t('This sheet or workbook is protected.'), 'warning');
		return false;
	}
	const { mode, operation, transpose, skipBlanks } = resolvePasteOptions(request);
	if (mode !== 'all' || operation !== 'none' || transpose || skipBlanks) {
		ctx.toast(ctx.t('Select one embedded object and use Copy, then Paste.'), 'info');
		return false;
	}
	const sheet = ctx.activeSheet();
	const { drawing, active } = ctx.selection.get();
	const destination =
		drawing !== undefined && copy.session.workbook.sheets[sheet]?.drawings[drawing]
			? { drawing }
			: active;
	try {
		const index = copy.paste(sheet, destination);
		const object = copy.session.workbook.sheets[sheet]?.drawings[index];
		if (object?.kind === 'embeddedObject') warnLocalObject(ctx, object);
		setDrawingSelection(ctx, [index]);
		return true;
	} catch (error) {
		ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), 'warning');
		return false;
	}
}
