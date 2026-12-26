/** How far an element is scrolled; one that runs right to left counts `scrollLeft` down from 0. */
const place = (el: HTMLElement) => ({ along: Math.abs(el.scrollLeft), top: el.scrollTop });

const runsLeft = (el: HTMLElement): boolean =>
	el.ownerDocument.defaultView?.getComputedStyle(el).direction === 'rtl';

/**
 * Scrolls two elements together by the distance either moves, keeping how far apart they are, as
 * Synchronous Scrolling does. Across it is the distance from the first column, so windows of
 * different directions follow each other. Returns the function that ends it.
 */
export function linkScrolling(a: HTMLElement, b: HTMLElement): () => void {
	const at = new Map([a, b].map((el) => [el, place(el)]));
	const follow = (from: HTMLElement, to: HTMLElement) => () => {
		const before = at.get(from)!;
		const now = place(from);
		const dx = now.along - before.along;
		const dy = now.top - before.top;
		at.set(from, now);
		// The other's own scroll event then finds that it has not moved since, and stops here.
		if (dx) {
			const along = Math.max(0, place(to).along + dx);
			to.scrollLeft = runsLeft(to) ? 0 - along : along;
		}
		if (dy) to.scrollTop += dy;
		if (dx || dy) at.set(to, place(to));
	};
	const fromA = follow(a, b);
	const fromB = follow(b, a);
	a.addEventListener('scroll', fromA, { passive: true });
	b.addEventListener('scroll', fromB, { passive: true });
	return () => {
		a.removeEventListener('scroll', fromA);
		b.removeEventListener('scroll', fromB);
	};
}
