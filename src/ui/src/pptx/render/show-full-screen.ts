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

/**
 * End the full screen of `root`, and then do `then`, which takes the show out of the page: at once
 * when it does not fill the screen. An element that is taken away while it fills the screen ends
 * the full screen of the page under it too (Chromium).
 */
export function afterFullScreen(root: Element | null | undefined, then: () => void): void {
	/** A video can lie over the show. More than a few layers are not ours. */
	const leave = async (layers: number): Promise<void> => {
		if (layers === 0 || !root || !fillsScreen(root, true)) return;
		await root.ownerDocument.exitFullscreen();
		await leave(layers - 1);
	};
	if (fillsScreen(root, true)) void leave(5).then(then, then);
	else then();
}
