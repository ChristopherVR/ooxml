/**
 * With `capabilities.copy` off a product refuses copy and cut of document content everywhere in
 * its element, including the fields that edit it (a formula bar, shape text, a dialog). These
 * fields hold no document content and keep their own clipboard: the shared find bar, search
 * boxes and the host's own File tab pages (`backstage.extraPages`).
 */
const OWN_CLIPBOARD = 'office-ui-find-bar, input[type="search"], [data-backstage-page^="host."]';

/** True when the clipboard event or drag comes from a field outside the document's content. */
export function hasOwnClipboard(event: Event): boolean {
	return event
		.composedPath()
		.some((node) => node instanceof Element && !!node.closest(OWN_CLIPBOARD));
}

/**
 * Copy off: a drag is a copy to whatever it is dropped on. A product's own drags (`own`, ids for
 * a drop inside the editor) keep their data and lose any text the browser added; a drag of
 * selected text, a link or a picture does not start.
 */
export function refuseDragOut(event: DragEvent, own: (type: string) => boolean): void {
	const data = event.dataTransfer;
	if (!data) return;
	const types = [...data.types];
	if (!types.some(own) || types.includes('Files')) {
		event.preventDefault();
		return;
	}
	for (const type of types) if (!own(type)) data.clearData(type);
}
