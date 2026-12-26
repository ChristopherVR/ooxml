// Floating pictures and shapes placed against the page or its margins on the editing surface,
// which flows as one long column: each anchor paragraph's page is found from where the text has
// flowed (a page's text height at a time, starting again after each page break), and the drawing's
// top is set from that page's top, as Print Layout places it.
import { Plugin } from 'prosemirror-state';
import type { PicturePlacement } from 'ooxml-core/docx';
import { floatTopOnPage } from 'ooxml-core/docx/layout';

/** What a drawing placed against the page needs: its vertical frame, offset or alignment and height. */
export interface PageAnchor extends Pick<
	PicturePlacement,
	'relativeFromV' | 'offsetYPx' | 'offsetYPercent' | 'alignV' | 'effectExtentPx' | 'alignToTwips'
> {
	offsetFromEffectBounds?: true;
	heightPx: number;
	/** Set through `margin-top` (a wrapping float) rather than `top`. */
	flow: boolean;
}

/** Plain offsets from the paragraph can already be expressed by the frame's CSS. */
export function pageAnchorOf(
	placement: PicturePlacement,
	heightPx: number,
): PageAnchor | undefined {
	const from = placement.relativeFromV;
	if (
		(!from || from === 'paragraph') &&
		!placement.alignV &&
		placement.offsetYPercent === undefined
	)
		return undefined;
	return {
		relativeFromV: from ?? 'paragraph',
		offsetYPx: placement.offsetYPx ?? 0,
		...(placement.offsetYPercent !== undefined ? { offsetYPercent: placement.offsetYPercent } : {}),
		...(placement.effectExtentPx ? { effectExtentPx: placement.effectExtentPx } : {}),
		...(placement.alignToTwips ? { alignToTwips: true } : {}),
		...(placement.truncateOffsetsToTwips && placement.align
			? { offsetFromEffectBounds: true }
			: {}),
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

/**
 * The top of a paragraph on its page, from its top in the flowed text (`y`), the flowed tops of the
 * page breaks before it, and the page's text height.
 */
export function paragraphTopOnPage(y: number, breaks: readonly number[], page: Page): number {
	const text = Math.max(1, page.heightPx - page.marginTopPx - page.marginBottomPx);
	const start = breaks.filter((top) => top <= y).at(-1) ?? 0;
	return page.marginTopPx + ((y - start) % text);
}

function length(style: CSSStyleDeclaration, name: string, fallback: number) {
	const value = Number.parseFloat(style.getPropertyValue(name));
	return Number.isFinite(value) ? value : fallback;
}

/** A collapsed range beside a float identifies its anchor's text line, even after wrapping. */
function anchorLine(drawing: HTMLElement, paragraph: Element, start: number, zoom: number) {
	const range = drawing.ownerDocument.createRange();
	range.setStartBefore(drawing);
	range.collapse(true);
	const box = range.getBoundingClientRect?.();
	const size = length(
		getComputedStyle(paragraph),
		'line-height',
		box?.height ? box.height / zoom : 0,
	);
	const offset = box?.height
		? (box.top - paragraph.getBoundingClientRect().top) / zoom - (size - box.height / zoom) / 2
		: 0;
	return { start: start + offset, size };
}

/** Sets the top of every page-anchored drawing in `root`, the editing surface. */
export function placePageAnchors(root: HTMLElement): void {
	const drawings = root.querySelectorAll<HTMLElement>('[data-page-anchor]');
	if (!drawings.length) return;
	const paper = root.closest<HTMLElement>('.dve-paper') ?? root;
	const style = paper.style;
	// A header or footer edited in place on its Print Layout page.
	const sheet = root.closest<HTMLElement>('.dve-print-page[data-margin-top]');
	const page = sheet
		? {
				heightPx: sheet.offsetHeight,
				marginTopPx: Number(sheet.dataset.marginTop),
				marginBottomPx: Number(sheet.dataset.marginBottom),
			}
		: {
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
		const y = top(paragraph);
		const start = sheet
			? (paragraph.getBoundingClientRect().top - sheet.getBoundingClientRect().top) / zoom
			: paragraphTopOnPage(y, breaks, page);
		const size = paragraph.getBoundingClientRect().height / zoom;
		const line =
			anchor.relativeFromV === 'line' ? anchorLine(drawing, paragraph, start, zoom) : undefined;
		const target = floatTopOnPage(anchor, page, { start, size }, line);
		// Absolute drawings use the CSS containing block, which need not be the paragraph.
		const parent = drawing.offsetParent;
		const origin = !anchor.flow && parent ? top(parent) + parent.clientTop : y;
		const offset = Math.round((target - start + y - origin) * 100) / 100;
		if (anchor.flow) drawing.style.marginTop = `${offset}px`;
		else drawing.style.top = `${offset}px`;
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
			// Changing to Web Layout or resizing the window reflows lines without an editor transaction.
			let width = 0;
			const observer =
				typeof ResizeObserver === 'undefined'
					? undefined
					: new ResizeObserver(([entry]) => {
							if (!entry || width === entry.contentRect.width) return;
							width = entry.contentRect.width;
							schedule();
						});
			observer?.observe(view.dom);
			schedule();
			return {
				update: schedule,
				destroy: () => {
					observer?.disconnect();
					if (frame) cancelAnimationFrame(frame);
				},
			};
		},
	});
}
