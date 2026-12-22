import type { LayoutFragment } from 'ooxml-core/docx/layout';

export interface PrintFragmentHit {
	element: HTMLElement;
	fragment: LayoutFragment;
}

const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

/** Measure the displayed glyph boxes, including CSS transforms, rather than the column width. */
function textOffset(element: HTMLElement, clientX: number): number | undefined {
	// A small-caps fragment draws its lowercase letters in child spans: walk every text node.
	const walker = element.ownerDocument.createTreeWalker(element, NodeFilter.SHOW_TEXT);
	const texts: Text[] = [];
	for (let node = walker.nextNode(); node; node = walker.nextNode()) texts.push(node as Text);
	if (!texts.length) return undefined;
	const range = element.ownerDocument.createRange();
	if (typeof range.getBoundingClientRect !== 'function') return undefined;
	const rtl = getComputedStyle(element).direction === 'rtl';
	let nearest: { distance: number; offset: number } | undefined;
	let base = 0;
	for (const text of texts) {
		for (const segment of graphemes.segment(text.textContent ?? '')) {
			range.setStart(text, segment.index);
			range.setEnd(text, segment.index + segment.segment.length);
			const rect = range.getBoundingClientRect();
			if (!rect.width) continue;
			for (const [x, offset] of [
				[rtl ? rect.right : rect.left, base + segment.index],
				[rtl ? rect.left : rect.right, base + segment.index + segment.segment.length],
			] as const) {
				const distance = Math.abs(clientX - x);
				if (!nearest || distance < nearest.distance) nearest = { distance, offset };
			}
		}
		base += text.length;
	}
	return nearest?.offset;
}

/** Returns undefined for old layout results that do not include fragment source ranges. */
export function resolveFragmentClick(
	fragments: PrintFragmentHit[],
	clientX: number,
): number | undefined {
	let nearest: { hit: PrintFragmentHit; distance: number } | undefined;
	for (const hit of fragments) {
		if (hit.fragment.sourceStart === undefined || hit.fragment.sourceEnd === undefined) continue;
		const rect = hit.element.getBoundingClientRect();
		const distance = Math.max(rect.left - clientX, clientX - rect.right, 0);
		if (!nearest || distance < nearest.distance) nearest = { hit, distance };
	}
	if (!nearest) return undefined;
	const { element, fragment } = nearest.hit;
	const start = fragment.sourceStart!;
	const end = fragment.sourceEnd!;
	if (start === end) return start;
	if (fragment.text.length === end - start && !fragment.leader && !fragment.object) {
		const measured = textOffset(element, clientX);
		if (measured !== undefined) return Math.min(end, start + measured);
	}
	const rect = element.getBoundingClientRect();
	const across = rect.width ? Math.min(1, Math.max(0, (clientX - rect.left) / rect.width)) : 0;
	const ratio = fragment.bidiDirection === 'rtl' ? 1 - across : across;
	if (fragment.text.length === end - start && !fragment.leader && !fragment.object) {
		const desired = (end - start) * ratio;
		const boundaries = [
			0,
			...[...graphemes.segment(fragment.text)].map((part) => part.index + part.segment.length),
		];
		return (
			start +
			boundaries.reduce(
				(nearest, boundary) =>
					Math.abs(boundary - desired) < Math.abs(nearest - desired) ? boundary : nearest,
				0,
			)
		);
	}
	return start + Math.round((end - start) * ratio);
}
