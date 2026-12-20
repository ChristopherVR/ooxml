import type { Block, DocumentModel, HeaderFooterContent } from '../model';
import type { LayoutPageGeometry, StoryMargins } from './input';
import type { TextMeasurer } from './measure';
import type { LayoutPageBox } from './result';
import { headerFooterForPage, pageNumberValues, type PageFieldContext } from './page-fields';
import { fillFields, flowStory } from './story-flow';
import { formatNoteNumber } from '../notes';
import { fieldName } from '../field-runs';
import { documentParagraphs } from '../cell-blocks';
import { drawingSizeKey, drawingSizePage } from './float-relative-size';
import type { LayoutReviewOptions } from './review-display';
import { twipsToPx } from './units';
import { twips } from '../index';
import { fillStoryPageReferences } from './page-references';

const DEFAULT_STORY_DISTANCE = twips(720);

export interface SectionStoryMarginInfo {
	key: string;
	firstDiffers: boolean;
	parityDiffers: boolean;
	usesNumberRestarts: boolean;
	/** A PAGE or NUMPAGES result changes the height of a header or footer from page to page. */
	numberDependent?: boolean;
}

type StoryMarginsProbe = (sectionIndex: number, page: LayoutPageGeometry) => SectionStoryMarginInfo;

const storyMarginsProbes = new WeakMap<StoryMargins, StoryMarginsProbe>();
const storyHeightCaches = new WeakMap<TextMeasurer, WeakMap<Block[], Map<string, number>>>();

export function getStoryMarginsInfo(
	storyMargins: StoryMargins | undefined,
	sectionIndex: number,
	page: LayoutPageGeometry,
): SectionStoryMarginInfo | undefined {
	if (!storyMargins) return undefined;
	return storyMarginsProbes.get(storyMargins)?.(sectionIndex, page);
}

/**
 * The page count a NUMPAGES field of a header or footer last showed, as Word saved it: the
 * estimate pagination starts from before it knows the document's length.
 */
export function savedStoryPageCount(model: DocumentModel): number | undefined {
	for (const section of model.sections ?? [])
		for (const slots of [section.headers, section.footers])
			for (const content of Object.values(slots ?? {}) as (HeaderFooterContent | undefined)[])
				for (const paragraph of documentParagraphs(content?.blocks ?? []))
					for (const run of paragraph.runs) {
						if (!run.field || fieldName(run.field.instr) !== 'NUMPAGES') continue;
						const count = Number.parseInt(run.text, 10);
						if (count > 0) return count;
					}
	return undefined;
}

/**
 * Body margins that clear each page's header and footer. Word measures a story with that page's
 * PAGE and NUMPAGES results, so a footer whose page number wraps onto another line only from
 * page 10 on takes room from those pages' body. `pageCount` gives NUMPAGES during pagination.
 */
export function createStoryMargins(
	model: DocumentModel,
	measurer: TextMeasurer,
	options: LayoutReviewOptions,
	note: (message: string) => void,
	pageCount: () => number | undefined = () => undefined,
	bookmarkPages: () => ReadonlyMap<string, string> | undefined = () => undefined,
): StoryMargins | undefined {
	const { sections, ...base } = model;
	if (!sections?.some((section) => section.headers || section.footers)) return undefined;
	let cache = storyHeightCaches.get(measurer);
	if (!cache) {
		cache = new WeakMap();
		storyHeightCaches.set(measurer, cache);
	}
	// Only reuse recalculated results within this pagination. A later pass in the same
	// session can have a different clock time or picture even on the same numbered page.
	const fieldHeights = new WeakMap<Block[], Map<string, number>>();
	const references = new WeakMap<
		ReadonlyMap<string, string>,
		WeakMap<HeaderFooterContent, Block[]>
	>();
	const referencedBlocks = (content: HeaderFooterContent): Block[] => {
		const labels = bookmarkPages();
		if (!labels?.size) return content.blocks;
		let stories = references.get(labels);
		if (!stories) references.set(labels, (stories = new WeakMap()));
		let blocks = stories.get(content);
		if (!blocks) {
			blocks = fillStoryPageReferences(content.blocks, labels, options.pageReferenceLanguage);
			stories.set(content, blocks);
		}
		return blocks;
	};
	const heightOf = (
		content: HeaderFooterContent,
		widthPx: number,
		page: LayoutPageBox,
		number: number,
		displayed: number,
		kind: 'headers' | 'footers',
		distancePx: number,
	): number => {
		const blocks = referencedBlocks(content);
		const sizePage = drawingSizePage(page, number);
		const count = pageCount();
		const values: PageFieldContext = {
			page: formatNoteNumber(
				displayed,
				sections[page.sectionIndex]?.pageNumbering?.format ?? 'decimal',
			),
			pageNumber: displayed,
			numPages: String(count ?? displayed),
			sectionPages: String(count ?? displayed),
			...(options.now ? { now: options.now } : {}),
			...(options.clockDefaults && { clockDefaults: options.clockDefaults }),
		};
		const filled = fillFields(blocks, values, model);
		const store = filled === blocks ? cache! : fieldHeights;
		let heights = store.get(blocks);
		if (!heights) store.set(blocks, (heights = new Map()));
		const fields = filled === blocks ? '' : `:${values.page}:${values.numPages}`;
		const key = `${drawingSizeKey(sizePage)}:${kind}:${distancePx}${fields}`;
		const cached = heights.get(key);
		if (cached !== undefined) return cached;
		const height = flowStory(
			base,
			filled,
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
		displayed = number,
	) => {
		// A negative margin tells Word to use the exact distance, allowing story overlap.
		if (nominal < 0) return -nominal;
		const content = headerFooterForPage(model, page, number, kind);
		const height = content ? heightOf(content, width, page, number, displayed, kind, distance) : 0;
		return height ? Math.max(nominal, distance + height) : nominal;
	};
	const fn: StoryMargins = (pages) => {
		const page = pages.at(-1)!;
		const section = sections[page.sectionIndex];
		const physicalNumber = page.index + 1;
		const displayed = usesNumberRestarts
			? (pageNumberValues(model, pages).at(-1) ?? physicalNumber)
			: physicalNumber;
		const number = model.evenAndOddHeaders ? displayed : physicalNumber;
		const width = Math.max(1, page.widthPx - page.marginLeftPx - page.marginRightPx);
		const footerInsetPx = computeMargin(
			page,
			number,
			width,
			'footers',
			0,
			twipsToPx(section?.footerDistanceTwips ?? DEFAULT_STORY_DISTANCE),
			displayed,
		);
		return {
			marginTopPx: computeMargin(
				page,
				number,
				width,
				'headers',
				page.marginTopPx,
				twipsToPx(section?.headerDistanceTwips ?? DEFAULT_STORY_DISTANCE),
				displayed,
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
		const probe = (pageInSection: number, number: number, displayed = number) => {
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
				t: computeMargin(stub, number, width, 'headers', page.marginTopPx, headerDist, displayed),
				b: computeMargin(
					stub,
					number,
					width,
					'footers',
					page.marginBottomPx,
					footerDist,
					displayed,
				),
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
		// Longer page numbers can wrap a story onto another line: compare the number widths.
		const numberDependent = [9, 99, 999].some((digits) => {
			const wide = probe(1, 1, digits + 1);
			return wide.t !== laterOdd.t || wide.b !== laterOdd.b;
		});
		return {
			...(numberDependent ? { numberDependent } : {}),
			key: `${numberDependent ? 'n' : ''}${firstOdd.t},${firstOdd.b}|${firstEven.t},${firstEven.b}|${laterOdd.t},${laterOdd.b}|${laterEven.t},${laterEven.b}|${usesNumberRestarts ? 1 : 0}`,
			firstDiffers,
			parityDiffers,
			usesNumberRestarts,
		};
	});
	return fn;
}
