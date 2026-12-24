/** Clipboard operations for the context menu. Nothing here pretends a denied permission succeeded. */
import { deleteFieldSelection } from 'ooxml-core/docx/ui';
import type { EditorView } from 'prosemirror-view';
import { pastePayload } from './paste-options';
import { readClipboardContents } from '../files/clipboard-read';
import { deleteCollapsedOutlineBranches } from './view-outline-selection';

/**
 * Cut or copy through the browser's own command so ProseMirror's clipboard serializer keeps rich
 * content; the async fallback keeps its HTML slice when that API is available.
 */
export async function copyOrCut(view: EditorView, op: 'cut' | 'copy'): Promise<boolean> {
	if (view.state.selection.empty || (op === 'cut' && !view.editable)) return false;
	view.focus();
	if (typeof document.execCommand === 'function' && document.execCommand(op)) return true;
	if (typeof navigator === 'undefined' || !navigator.clipboard) return false;
	const { doc, selection } = view.state;
	const { dom, text } = view.serializeForClipboard(selection.content());
	try {
		if (navigator.clipboard.write && typeof ClipboardItem !== 'undefined') {
			await navigator.clipboard.write([
				new ClipboardItem({
					'text/html': new Blob([dom.innerHTML], { type: 'text/html' }),
					'text/plain': new Blob([text], { type: 'text/plain' }),
				}),
			]);
		} else if (navigator.clipboard.writeText) await navigator.clipboard.writeText(text);
		else return false;
	} catch {
		return false;
	}
	// A permission prompt can outlive the selection: never delete newly selected content.
	if (
		op === 'cut' &&
		!view.isDestroyed &&
		view.editable &&
		view.state.doc.eq(doc) &&
		view.state.selection.eq(selection)
	)
		view.dispatch(
			(
				deleteCollapsedOutlineBranches(view.state) ??
				deleteFieldSelection(view.state) ??
				view.state.tr.deleteSelection()
			)
				.scrollIntoView()
				.setMeta('uiEvent', 'cut'),
		);
	return true;
}

/**
 * Uses ProseMirror's HTML parser for formatted content, with a plain-text API fallback. What was
 * read is recorded, so Paste Options can paste it again another way.
 */
export async function pasteClipboard(view: EditorView, plainText = false): Promise<boolean> {
	if (!view.editable) return false;
	const { doc, selection } = view.state;
	try {
		const contents = await readClipboardContents();
		if (!contents || !view.editable || view.isDestroyed) return false;
		if (view.state.doc !== doc || !selection.eq(view.state.selection)) return false;
		if (!plainText && !contents.html && contents.rtf)
			return pastePayload(view, contents.rtf, 'source');
		const payload = { html: contents.html, text: contents.text ?? '' };
		if (!plainText && contents.html !== null)
			return contents.html ? pastePayload(view, payload, 'source') : true;
		if (contents.text === null) return false;
		return contents.text ? pastePayload(view, payload, 'text') : true;
	} catch {
		return false;
	}
}
