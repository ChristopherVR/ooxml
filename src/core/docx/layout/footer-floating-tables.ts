import type { LayoutBlock } from './input';
import type { DrawingSizePage } from './float-relative-size';
import { inFlow, type LayoutBlockBox } from './result';

/** How a footer's floating tables change the height it takes from the body. */
export interface FooterFloatingTables {
	/** The height of the tallest table floating against the margins: the least the footer takes. */
	reservePx: number;
	/** How far the footer's text moves down below the tables floating against the page. */
	shiftPx: number;
}

/** Where a footer table floating against the page stands on the physical page, if known. */
function pageTableSpan(
	box: LayoutBlockBox,
	block: LayoutBlock | undefined,
	page: DrawingSizePage,
): { topPx: number; bottomPx: number } | undefined {
	const floating = block?.kind === 'table' ? block.floating : undefined;
	if (floating?.relativeFromV !== 'page') return undefined;
	const { alignV } = floating;
	const topPx =
		alignV === 'bottom'
			? page.heightPx - box.heightPx
			: alignV === 'top'
				? 0
				: alignV === 'center'
					? (page.heightPx - box.heightPx) / 2
					: alignV === undefined
						? floating.offsetYPx
						: undefined;
	if (topPx === undefined) return undefined;
	return {
		topPx: topPx - floating.distance.topPx,
		bottomPx: topPx + box.heightPx + floating.distance.bottomPx,
	};
}

/**
 * The room a footer's floating tables take, apart from its flow. Word reserves a footer as tall as
 * a floating table placed against the margins, although the table sits at its own position: the
 * body stops the footer distance plus the table's height above the page bottom (2462). Word lays
 * the footer's text out from the top of the bottom margin, around the tables floating against
 * the page: a paragraph that meets such a table moves below it, and the footer then reaches from
 * that top down to the paragraph, whatever the table's own height; a table that meets none of
 * the footer's text takes no room from the body (R-pied-flottant-fin.docx, 2462).
 */
export function footerFloatingTables(
	boxes: readonly LayoutBlockBox[],
	blocks: readonly LayoutBlock[],
	page?: DrawingSizePage,
): FooterFloatingTables {
	let reservePx = 0;
	const spans: { topPx: number; bottomPx: number }[] = [];
	for (const box of boxes) {
		if (box.kind !== 'table' || !box.floating) continue;
		const block = blocks.find((candidate) => candidate.id === box.blockId);
		const span = page ? pageTableSpan(box, block, page) : undefined;
		if (span) {
			spans.push(span);
			continue;
		}
		const anchor = block?.kind === 'table' ? block.floating?.relativeFromV : undefined;
		if (anchor === 'page' || anchor === 'margin') reservePx = Math.max(reservePx, box.heightPx);
	}
	let shiftPx = 0;
	if (spans.length && page) {
		// From the margin's top even when the footer distance leaves less room below it.
		const startPx = page.heightPx - Math.abs(page.marginBottomPx);
		for (const box of boxes) {
			if (!inFlow(box)) continue;
			const topPx = startPx + box.yPx + shiftPx;
			for (const span of spans)
				if (topPx < span.bottomPx && topPx + box.heightPx > span.topPx)
					shiftPx += span.bottomPx - (startPx + box.yPx + shiftPx);
		}
	}
	return { reservePx, shiftPx };
}
