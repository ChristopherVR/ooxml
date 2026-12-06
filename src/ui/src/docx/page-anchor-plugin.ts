// Floating pictures and shapes placed against the page or its margins on the editing surface,
// which flows as one long column: each anchor paragraph's page is found from where the text has
// flowed (a page's text height at a time, starting again after each page break), and the drawing's
// top is set from that page's top, as Print Layout places it.
import { Plugin } from 'prosemirror-state';
import type { PicturePlacement } from 'ooxml-core/docx';

/** What a drawing placed against the page needs: its vertical frame, offset or alignment and height. */
export interface PageAnchor {
	from: 'page' | 'margin' | 'topMargin' | 'bottomMargin';
	offsetPx: number;
	alignV?: PicturePlacement['alignV'];
	heightPx: number;
	/** Set through `margin-top` (a wrapping float) rather than `top`. */
	flow: boolean;
}

const FROM = new Set([
	'page',
	'margin',
	'topMargin',
	'bottomMargin',
	'insideMargin',
	'outsideMargin',
]);

/** The page anchor of a placement, or undefined for one measured from its paragraph or line. */
export function pageAnchorOf(
	placement: PicturePlacement,
	heightPx: number,
): PageAnchor | undefined {
	const from = placement.relativeFromV;
	if (!from || !FROM.has(from)) return undefined;
	return {
		from:
			from === 'insideMargin' || from === 'outsideMargin' ? 'page' : (from as PageAnchor['from']),
		offsetPx: placement.offsetYPx ?? 0,
		...(placement.alignV ? { alignV: placement.alignV } : {}),
		heightPx,
		flow: placement.wrap !== 'none',
	};
}

interface Page {
	heightPx: number;
	marginTopPx: number;
	marginBottomPx: number;
}

/** The drawing's top on its page. */
export function pageTop(anchor: PageAnchor, page: Page): number {
	const area =
		anchor.from === 'page'
			? { start: 0, size: page.heightPx }
			: anchor.from === 'topMargin'
				? { start: 0, size: page.marginTopPx }
				: anchor.from === 'bottomMargin'
					? { start: page.heightPx - page.marginBottomPx, size: page.marginBottomPx }
					: {
							start: page.marginTopPx,
							size: page.heightPx - page.marginTopPx - page.marginBottomPx,
						};
	if (!anchor.alignV) return area.start + anchor.offsetPx;
	const side =
		anchor.alignV === 'bottom' || anchor.alignV === 'outside'
			? 1
			: anchor.alignV === 'center'
				? 0.5
				: 0;
	return area.start + (area.size - anchor.heightPx) * side;
}

/**
 * The top of a paragraph on its page, from its top in the flowed text (`y`), the flowed tops of the
 * page breaks before it, and the page's text height.
 */
export function paragraphTopOnPage(y: number, breaks: readonly number[], page: Page): number {
	const text = Math.max(1, page.heightPx - page.marginTopPx - page.marginBottomPx);
	const start = breaks.filter((top) => top <= y).at(-1) ?? 0;
	return page.marginTopPx + ((y - start) % text);
}

const length = (style: CSSStyleDeclaration, name: string, fallback: number) =>
	Number.parseFloat(style.getPropertyValue(name)) || fallback;

/** Sets the top of every page-anchored drawing in `root`, the editing surface. */
export function placePageAnchors(root: HTMLElement): void {
	const drawings = root.querySelectorAll<HTMLElement>('[data-page-anchor]');
	if (!drawings.length) return;
	const paper = root.closest<HTMLElement>('.dve-paper') ?? root;
	const style = paper.style;
	const page = {
		heightPx: length(style, '--dve-page-height', 1056),
		marginTopPx: length(style, '--dve-margin-top', 96),
		marginBottomPx: length(style, '--dve-margin-bottom', 96),
	};
	const box = root.getBoundingClientRect();
	const zoom = root.offsetWidth ? box.width / root.offsetWidth || 1 : 1;
	const top = (element: Element) => (element.getBoundingClientRect().top - box.top) / zoom;
	const breaks = Array.from(
		root.querySelectorAll('[data-docx-break="page"]'),
		(marker) =>
			top(marker.closest('p') ?? marker) +
			((marker.closest('p') as HTMLElement | null)?.offsetHeight ?? 0),
	).sort((a, b) => a - b);
	for (const drawing of drawings) {
		let anchor: PageAnchor;
		try {
			anchor = JSON.parse(drawing.dataset.pageAnchor ?? '') as PageAnchor;
		} catch {
			continue;
		}
		const paragraph = drawing.closest('p, li, td, th') ?? drawing.parentElement;
		if (!paragraph) continue;
		const offset = pageTop(anchor, page) - paragraphTopOnPage(top(paragraph), breaks, page);
		if (anchor.flow) drawing.style.marginTop = `${Math.max(0, Math.round(offset * 100) / 100)}px`;
		else drawing.style.top = `${Math.round(offset * 100) / 100}px`;
	}
}

/** Keeps page-anchored drawings at their page positions as the text flows and changes. */
export function pageAnchorPlugin(): Plugin {
	return new Plugin({
		view(view) {
			let frame = 0;
			const schedule = () => {
				if (frame || typeof requestAnimationFrame !== 'function') return;
				frame = requestAnimationFrame(() => {
					frame = 0;
					placePageAnchors(view.dom as HTMLElement);
				});
			};
			schedule();
			return {
				update: schedule,
				destroy: () => {
					if (frame) cancelAnimationFrame(frame);
				},
			};
		},
	});
}
