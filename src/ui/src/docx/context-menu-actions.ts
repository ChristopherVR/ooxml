/** Clipboard operations for the context menu. Nothing here pretends a denied permission succeeded. */
import { deleteFieldSelection } from 'ooxml-core/docx/ui';
import type { EditorView } from 'prosemirror-view';
import { readClipboardContents } from '../files/clipboard-read';
import { copiedParts, copyOrigin, COPY_FORMAT, pasteTools, sharesCopies } from './copied-parts';
import { pastePayload } from './paste-options';
import { prepareCopy } from './paste-tools';
import { deleteCollapsedOutlineBranches } from './view-outline-selection';

/** Browsers that support custom formats on the async clipboard name them with a web prefix. */
function clipboardItem(
	view: EditorView,
	{ dom, text, slice }: ReturnType<EditorView['serializeForClipboard']>,
): ClipboardItem {
	const html = dom.innerHTML;
	const formats = {
		'text/html': new Blob([html], { type: 'text/html' }),
		'text/plain': new Blob([text], { type: 'text/plain' }),
	};
	const web = `web ${COPY_FORMAT}`;
	try {
		const parts = sharesCopies(view) && ClipboardItem.supports?.(web) && copiedParts(html);
		const sent = parts && pasteTools()?.packCopy(parts, slice);
		if (sent)
			return new ClipboardItem({ ...formats, [web]: new Blob([sent], { type: COPY_FORMAT }) });
	} catch {
		// The optional custom format must not prevent copying the HTML and text.
	}
	return new ClipboardItem(formats);
}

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
	const copy = view.serializeForClipboard(selection.content());
	try {
		if (navigator.clipboard.write && typeof ClipboardItem !== 'undefined') {
			await navigator.clipboard.write([clipboardItem(view, copy)]);
		} else if (navigator.clipboard.writeText) await navigator.clipboard.writeText(copy.text);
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
	if (view.isDestroyed || !view.editable) return false;
	const { doc, selection } = view.state;
	const current = () =>
		!view.isDestroyed &&
		view.editable &&
		view.state.doc === doc &&
		selection.eq(view.state.selection);
	try {
		const contents = await readClipboardContents(false, (html) =>
			!plainText && current() && copyOrigin(view, html) === 'clipboard' ? COPY_FORMAT : undefined,
		);
		if (!contents || !current()) return false;
		if (!plainText && !contents.html && contents.rtf)
			return pastePayload(view, contents.rtf, 'source');
		const payload = { html: contents.html, text: contents.text ?? '' };
		if (!plainText && contents.html !== null) {
			const { html, custom } = contents;
			if (custom || (!pasteTools() && copyOrigin(view, html) === 'known')) {
				await prepareCopy(view, html, custom, current);
				if (!current()) return false;
			}
			return html ? pastePayload(view, payload, 'source') : true;
		}
		if (contents.text === null) return false;
		return contents.text ? pastePayload(view, payload, 'text') : true;
	} catch {
		return false;
	}
}
