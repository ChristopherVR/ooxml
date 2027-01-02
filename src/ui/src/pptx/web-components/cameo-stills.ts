/**
 * The last camera picture of each Cameo, for the slides pane and the slide sorter. Pictures are kept
 * in the memory of this page only, apart for each viewer on it, and are no part of the presentation.
 */
const VIEWER = '[data-pptx-editor-chrome], [data-pptx-viewer]';
const CHANGED = 'pptx-cameo-still';
const pictures = new WeakMap<Element, Map<string, string>>();

/** The viewer `from` belongs to, or the page for parts a host shows outside one. */
export const cameoViewer = (from: Element): Element =>
	from.closest(VIEWER) ?? from.ownerDocument.documentElement;

export const cameoPicture = (viewer: Element, id: string): string | undefined =>
	pictures.get(viewer)?.get(id);

/** Show `picture` on the stills of a Cameo; without one they show its poster again. */
export function setCameoPicture(viewer: Element, id: string, picture: string | undefined): void {
	if (cameoPicture(viewer, id) === picture) return;
	const kept = pictures.get(viewer) ?? new Map<string, string>();
	pictures.set(viewer, kept);
	if (picture) kept.set(id, picture);
	else kept.delete(id);
	viewer.dispatchEvent(new CustomEvent(CHANGED, { detail: id }));
}

/** Call `listener` when the picture of `id` changes. Returns the unsubscribe. */
export function watchCameoPicture(viewer: Element, id: string, listener: () => void): () => void {
	const changed = (event: Event) => {
		if ((event as CustomEvent<string>).detail === id) listener();
	};
	viewer.addEventListener(CHANGED, changed);
	return () => viewer.removeEventListener(CHANGED, changed);
}
