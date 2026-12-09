import { documentParagraphs } from '../cell-blocks';
import type { DocumentModel, HeaderFooterContent } from '../model';
import type { LayoutDocumentInput } from './input';
import type { TextMeasurer } from './measure';
import { pageNumberValues } from './page-fields';
import type { LayoutPageBox } from './result';
import type { LayoutReviewOptions } from './review-display';
import { createPageStories, type PlacedStory } from './story-flow';
import {
	FLOATING_TABLE_MIN_SIDE_WIDTH_PX,
	floatExclusions,
	wrapsText,
	type Exclusion,
} from './wrap';

export function createStoryWrap(
	model: DocumentModel,
	measurer: TextMeasurer,
	options: LayoutReviewOptions,
	note: (message: string) => void,
): LayoutDocumentInput['storyWrap'] {
	// Header and footer tables floating against the page or the margins (w:tblpPr) wrap the body
	// as their pictures do: in 2462 the default header's table at the page bottom sends the body
	// line that would reach it to the next page.
	const pageTables = (content: HeaderFooterContent) =>
		content.blocks.flatMap((block) =>
			block.type === 'table' && block.floating && block.floating.verticalAnchor !== 'text'
				? [block.id]
				: [],
		);
	const canWrap = (content: HeaderFooterContent) =>
		pageTables(content).length > 0 ||
		documentParagraphs(content.blocks).some((p) =>
			p.runs.some(({ image }) => image?.anchored && wrapsText(image.placement ?? {})),
		);
	const content = new Set(
		model.sections?.flatMap((section) => [
			...Object.values(section.headers ?? {}),
			...Object.values(section.footers ?? {}),
		]),
	);
	if (![...content].some(canWrap)) return undefined;

	const restarts = model.sections?.some((section) => section.pageNumbering?.start !== undefined);
	return (previousPages) => {
		const stories = createPageStories(model, previousPages, measurer, options, note);
		const previousNumbers = restarts ? pageNumberValues(model, previousPages) : undefined;
		const cache = new WeakMap<LayoutPageBox, Exclusion[]>();
		return (pages, page) => {
			const stored = cache.get(page);
			if (stored) return stored;
			const numbers =
				pages === previousPages
					? previousNumbers
					: restarts
						? pageNumberValues(model, pages)
						: undefined;
			const number = numbers?.[page.index] ?? page.index + 1;
			const exclusions = stories(page.index, page, number).flatMap((story) => [
				...floatExclusions(story.floats),
				...tableExclusions(story, pageTables(story.content)),
			]);
			cache.set(page, exclusions);
			return exclusions;
		};
	};
}

/** The areas a story's floating tables, placed on the physical page, take from the body. */
function tableExclusions(story: PlacedStory, ids: readonly string[]): Exclusion[] {
	if (!ids.length) return [];
	return story.blocks.flatMap((box) => {
		if (box.kind !== 'table' || !box.floating || !ids.includes(box.blockId)) return [];
		const distance = box.floating;
		return [
			{
				xPx: story.x + (box.xPx ?? 0) - distance.leftPx,
				yPx: story.y + box.yPx - distance.topPx,
				widthPx: (box.widthPx ?? 0) + distance.leftPx + distance.rightPx,
				heightPx: box.heightPx + distance.topPx + distance.bottomPx,
				topAndBottom: false,
				bothSides: true,
				minSideWidthPx: FLOATING_TABLE_MIN_SIDE_WIDTH_PX,
				fromTable: true,
			},
		];
	});
}
