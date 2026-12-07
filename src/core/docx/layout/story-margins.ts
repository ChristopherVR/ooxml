import type { DocumentModel, HeaderFooterContent } from '../model';
import type { LayoutPageGeometry, StoryMargins } from './input';
import type { TextMeasurer } from './measure';
import type { LayoutPageBox } from './result';
import { headerFooterForPage, pageNumberValues } from './page-fields';
import { flowStory } from './story-flow';
import { drawingSizeKey, drawingSizePage } from './float-relative-size';
import type { LayoutReviewOptions } from './review-display';
import { twipsToPx } from './units';
import { twips } from '../index';

const DEFAULT_STORY_DISTANCE = twips(720);

export interface SectionStoryMarginInfo {
	key: string;
	firstDiffers: boolean;
	parityDiffers: boolean;
	usesNumberRestarts: boolean;
}

type StoryMarginsProbe = (sectionIndex: number, page: LayoutPageGeometry) => SectionStoryMarginInfo;

const storyMarginsProbes = new WeakMap<StoryMargins, StoryMarginsProbe>();
const storyHeightCaches = new WeakMap<
	TextMeasurer,
	WeakMap<HeaderFooterContent, Map<string, number>>
>();

export function getStoryMarginsInfo(
	storyMargins: StoryMargins | undefined,
	sectionIndex: number,
	page: LayoutPageGeometry,
): SectionStoryMarginInfo | undefined {
	if (!storyMargins) return undefined;
	return storyMarginsProbes.get(storyMargins)?.(sectionIndex, page);
}

export function createStoryMargins(
	model: DocumentModel,
	measurer: TextMeasurer,
	options: LayoutReviewOptions,
	note: (message: string) => void,
): StoryMargins | undefined {
	const { sections, ...base } = model;
	if (!sections?.some((section) => section.headers || section.footers)) return undefined;
	let cache = storyHeightCaches.get(measurer);
	if (!cache) {
		cache = new WeakMap();
		storyHeightCaches.set(measurer, cache);
	}
	const heightOf = (
		content: HeaderFooterContent,
		widthPx: number,
		page: LayoutPageBox,
		number: number,
		kind: 'headers' | 'footers',
		distancePx: number,
	): number => {
		let heights = cache!.get(content);
		if (!heights) cache!.set(content, (heights = new Map()));
		const sizePage = drawingSizePage(page, number);
		const key = `${drawingSizeKey(sizePage)}:${kind}:${distancePx}`;
		const cached = heights.get(key);
		if (cached !== undefined) return cached;
		const height = flowStory(
			base,
			content.blocks,
			widthPx,
			measurer,
			options,
			note,
			sizePage,
			kind === 'footers' ? distancePx : undefined,
			kind === 'headers' ? { topPx: distancePx, pageNumber: number } : undefined,
		).heightPx;
		heights.set(key, height);
		return height;
	};
	const usesNumberRestarts = sections.some((section) => section.pageNumbering?.start !== undefined);
	const computeMargin = (
		page: LayoutPageBox,
		number: number,
		width: number,
		kind: 'headers' | 'footers',
		nominal: number,
		distance: number,
	) => {
		// A negative margin tells Word to use the exact distance, allowing story overlap.
		if (nominal < 0) return -nominal;
		const content = headerFooterForPage(model, page, number, kind);
		const height = content
			? heightOf(content, width, page, number, kind, distance)
			: 0;
		return height ? Math.max(nominal, distance + height) : nominal;
	};
	const fn: StoryMargins = (pages) => {
		const page = pages.at(-1)!;
		const section = sections[page.sectionIndex];
		const physicalNumber = page.index + 1;
		const number =
			model.evenAndOddHeaders && usesNumberRestarts
				? (pageNumberValues(model, pages).at(-1) ?? physicalNumber)
				: physicalNumber;
		const width = Math.max(1, page.widthPx - page.marginLeftPx - page.marginRightPx);
		const footerInsetPx = computeMargin(
			page,
			number,
			width,
			'footers',
			0,
			twipsToPx(section?.footerDistanceTwips ?? DEFAULT_STORY_DISTANCE),
		);
		return {
			marginTopPx: computeMargin(
				page,
				number,
				width,
				'headers',
				page.marginTopPx,
				twipsToPx(section?.headerDistanceTwips ?? DEFAULT_STORY_DISTANCE),
			),
			marginBottomPx:
				page.marginBottomPx < 0
					? -page.marginBottomPx
					: Math.max(page.marginBottomPx, footerInsetPx),
			...(footerInsetPx ? { footerInsetPx } : {}),
		};
	};
	storyMarginsProbes.set(fn, (sectionIndex, page) => {
		const section = sections[sectionIndex];
		const width = Math.max(1, page.widthPx - page.marginLeftPx - page.marginRightPx);
		const headerDist = twipsToPx(section?.headerDistanceTwips ?? DEFAULT_STORY_DISTANCE);
		const footerDist = twipsToPx(section?.footerDistanceTwips ?? DEFAULT_STORY_DISTANCE);
		const probe = (pageInSection: number, number: number) => {
			const stub: LayoutPageBox = {
				index: number - 1,
				sectionIndex,
				pageInSection,
				widthPx: page.widthPx,
				heightPx: page.heightPx,
				marginTopPx: page.marginTopPx,
				marginRightPx: page.marginRightPx,
				marginBottomPx: page.marginBottomPx,
				marginLeftPx: page.marginLeftPx,
				columns: [],
			};
			return {
				t: computeMargin(stub, number, width, 'headers', page.marginTopPx, headerDist),
				b: computeMargin(stub, number, width, 'footers', page.marginBottomPx, footerDist),
			};
		};
		const firstOdd = probe(0, 1);
		const firstEven = model.evenAndOddHeaders ? probe(0, 2) : firstOdd;
		const laterOdd = probe(1, 1);
		const laterEven = model.evenAndOddHeaders ? probe(1, 2) : laterOdd;
		const firstDiffers =
			firstOdd.t !== laterOdd.t ||
			firstOdd.b !== laterOdd.b ||
			firstEven.t !== laterEven.t ||
			firstEven.b !== laterEven.b;
		const parityDiffers =
			firstOdd.t !== firstEven.t ||
			firstOdd.b !== firstEven.b ||
			laterOdd.t !== laterEven.t ||
			laterOdd.b !== laterEven.b;
		return {
			key: `${firstOdd.t},${firstOdd.b}|${firstEven.t},${firstEven.b}|${laterOdd.t},${laterOdd.b}|${laterEven.t},${laterEven.b}|${usesNumberRestarts ? 1 : 0}`,
			firstDiffers,
			parityDiffers,
			usesNumberRestarts,
		};
	});
	return fn;
}
