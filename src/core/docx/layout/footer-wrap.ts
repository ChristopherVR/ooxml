import type { DrawingSizePage } from './float-relative-size';
import type { LayoutDocumentInput, LayoutFloat } from './input';
import { positionFloats } from './position-floats';
import type { LayoutPageBox } from './result';
import { floatExclusion, type Exclusion } from './wrap';

/** A wrapping drawing in the bottom margin can expand its own footer towards the body. */
export function footerWrapExclusions(
	input: LayoutDocumentInput,
	story: LayoutPageBox,
	page: DrawingSizePage,
	distancePx: number,
	heightPx: number,
): Exclusion[] {
	if (page.marginBottomPx < 0) return [];
	const anchors = new Map<string, LayoutFloat>();
	for (const block of input.sections[0]?.blocks ?? []) {
		if (block.kind !== 'paragraph') continue;
		for (const [index, float] of (block.floats ?? []).entries()) {
			if (
				float.relativeFromV === 'bottomMargin' &&
				float.wrap === 'square' &&
				float.alignV === undefined &&
				float.offsetYPercent === undefined
			)
				anchors.set(`${block.id}:${float.index ?? index}`, float);
		}
	}
	if (!anchors.size) return [];
	const storyTop = page.heightPx - distancePx - heightPx;
	const frame: LayoutPageBox = {
		...story,
		...page,
		marginBottomPx: Math.max(page.marginBottomPx, distancePx + heightPx),
		drawingSizePage: page,
	};
	positionFloats(input, [frame], storyTop, undefined, page.insideOnRight ? 2 : 1);
	const exclusions: Exclusion[] = [];
	for (const float of frame.floats ?? []) {
		const anchor = anchors.get(`${float.blockId}:${float.index}`);
		if (!anchor) continue;
		const top = anchor.wrapVerticalPx?.top ?? 0;
		const bottom = anchor.wrapVerticalPx?.bottom ?? 0;
		if (float.yPx + float.heightPx + bottom <= storyTop || float.yPx - top >= storyTop + heightPx)
			continue;
		// Word reflows the footer with the wrapping drawing positioned from its start. When
		// the story grows, its new top becomes the start of the enlarged bottom margin.
		const exclusion = floatExclusion({
			...float,
			xPx: float.xPx - page.marginLeftPx,
			yPx: float.yPx - float.originYPx,
		});
		exclusion.yPx -= top;
		exclusion.heightPx += top + bottom;
		exclusions.push(exclusion);
	}
	return exclusions;
}
