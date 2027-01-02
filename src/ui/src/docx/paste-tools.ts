// Loads the code that brings copied parts into a document when text is first selected. Only the
// editor itself imports this: a module that lazy code shares would repeat its list of files.
import type { EditorView } from 'prosemirror-view';
import {
	copiedParts,
	copyOrigin,
	keepReceived,
	setPasteTools,
	type PasteTools,
} from './copied-parts';

let loading: Promise<PasteTools | undefined> | undefined;

export const loadPasteTools = (): Promise<PasteTools | undefined> =>
	(loading ??= import('./pasted-parts').then(
		setPasteTools,
		// Offline: the next copy tries again.
		() => (loading = undefined),
	));

/** Validate a foreign copy before registering it. Permission and destination can change meanwhile. */
export async function prepareCopy(
	view: EditorView,
	html: string,
	sent: string | Blob | undefined,
	current: () => boolean,
	incomplete?: () => void,
): Promise<void> {
	const tools = await loadPasteTools();
	if (!current()) return;
	if (!tools) return incomplete?.();
	// Not for long: it began with the copy.
	await copiedParts(html, view)?.carry?.();
	if (!current()) return;
	if (!sent || copyOrigin(view, html) !== 'clipboard') return;
	const parts = await tools.readCopy(sent);
	if (parts && current() && copyOrigin(view, html) === 'clipboard') keepReceived(html, parts);
}
