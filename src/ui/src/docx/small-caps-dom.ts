import { smallCapsRuns, smallCapsSizePt } from 'ooxml-core/docx/ui';

/**
 * The CSS of a lowercase piece of a small-caps run of `sizePt`: a capital at Word's size for it.
 * The editing view's decoration for a piece shares its element with the run's own decoration, whose
 * font size would win; the size is important so the piece's holds.
 */
export const smallCapsPieceCss = (sizePt: number | undefined): string =>
	`text-transform:uppercase;font-size:${sizePt === undefined ? '0.8em' : `${smallCapsSizePt(sizePt)}pt`} !important`;

/**
 * Small caps as Word draws them (#450): each lowercase letter (and the spaces among them) as a
 * capital at Word's small-caps size (0.8 of the run's, on a half point), the rest at full size, in the font's own capitals, where the
 * browser's `font-variant-caps` would draw the font's small-cap glyphs or its own synthesis. The
 * text content stays the source text. Print Layout, previews and the editing view share this.
 */
export function smallCapsNodes(text: string, sizePt?: number): (Text | HTMLElement)[] {
	return smallCapsRuns(text, 0).map((part) => {
		const piece = text.slice(part.from, part.to);
		if (!part.small) return document.createTextNode(piece);
		const small = document.createElement('span');
		small.className = 'dve-small-caps';
		small.style.cssText = smallCapsPieceCss(sizePt);
		small.textContent = piece;
		return small;
	});
}

/** Replaces `el`'s content with `text` drawn in small caps. */
export function appendSmallCaps(el: HTMLElement, text: string, sizePt?: number): void {
	el.append(...smallCapsNodes(text, sizePt));
}

/** Draws every text node under `root` in small caps. */
export function applySmallCaps(root: Node, sizePt?: number): void {
	const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
	const texts: Text[] = [];
	for (let node = walker.nextNode(); node; node = walker.nextNode()) texts.push(node as Text);
	for (const text of texts)
		if (text.data && !(text.parentElement?.classList.contains('dve-small-caps') ?? false))
			text.replaceWith(...smallCapsNodes(text.data, sizePt));
}
