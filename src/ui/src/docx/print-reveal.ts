// The highlight `reveal()` draws in Print Layout: boxes over a range of the laid-out pages that
// fade and go by themselves, after the first is scrolled into view. The document never changes.

/** How long the highlight stays, matching the fade in print.css. */
const REVEAL_MS = 1600;

/** Draws `rects` (viewport boxes) over `pages` for a moment and scrolls to them; false without any. */
export function flashRects(pages: HTMLElement, rects: readonly DOMRect[]): boolean {
	pages.querySelector(':scope > .dve-print-reveal-layer')?.remove();
	if (!rects.length) return false;
	const layer = pages.ownerDocument.createElement('div');
	layer.className = 'dve-print-reveal-layer';
	layer.setAttribute('aria-hidden', 'true');
	// The pages container is zoomed: convert viewport boxes back to its CSS coordinates.
	const parent = pages.getBoundingClientRect();
	const scale = (pages.offsetWidth ? parent.width / pages.offsetWidth : 1) || 1;
	for (const rect of rects) {
		const box = pages.ownerDocument.createElement('div');
		box.className = 'dve-print-reveal';
		Object.assign(box.style, {
			left: `${(rect.left - parent.left) / scale}px`,
			top: `${(rect.top - parent.top) / scale}px`,
			width: `${rect.width / scale}px`,
			height: `${rect.height / scale}px`,
		});
		layer.append(box);
	}
	pages.append(layer);
	layer.firstElementChild?.scrollIntoView?.({ block: 'center', inline: 'nearest' });
	setTimeout(() => layer.remove(), REVEAL_MS);
	return true;
}
