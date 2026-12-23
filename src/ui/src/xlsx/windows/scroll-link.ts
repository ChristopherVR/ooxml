/**
 * Scrolls two elements together by the distance either moves, keeping how far apart they are, as
 * Synchronous Scrolling does. Returns the function that ends it.
 */
export function linkScrolling(a: HTMLElement, b: HTMLElement): () => void {
	const at = new Map([a, b].map((el) => [el, { left: el.scrollLeft, top: el.scrollTop }]));
	const note = (el: HTMLElement) => at.set(el, { left: el.scrollLeft, top: el.scrollTop });
	const follow = (from: HTMLElement, to: HTMLElement) => () => {
		const before = at.get(from)!;
		const dx = from.scrollLeft - before.left;
		const dy = from.scrollTop - before.top;
		note(from);
		// The other's own scroll event then finds that it has not moved since, and stops here.
		if (dx) to.scrollLeft += dx;
		if (dy) to.scrollTop += dy;
		if (dx || dy) note(to);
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
