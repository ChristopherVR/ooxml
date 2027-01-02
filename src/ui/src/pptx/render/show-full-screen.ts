/**
 * Whether a slide show fills the screen, for the bindings that ask the browser for it.
 *
 * `document.fullscreenElement` alone does not tell: a page can fill the screen with the viewer in
 * it, and a video on a slide can, over the show or without it.
 *
 * @module render/show-full-screen
 */

/**
 * Whether `root`, the element of the show, fills the screen. `did` says whether it did before: then
 * something in it that does lies over the show, which comes back after it.
 */
export function fillsScreen(root: Element | null | undefined, did = false): boolean {
	if (!root) return false;
	const tree = root.getRootNode();
	// Inside a shadow root the document names its host.
	const full = (tree instanceof ShadowRoot ? tree : root.ownerDocument).fullscreenElement;
	return Boolean(full) && (full === root || (did && root.contains(full)));
}
