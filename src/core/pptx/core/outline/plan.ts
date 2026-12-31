/**
 * Turns an outline into the slides of the deck: a layout for each, and further slides for lists
 * and tables that are too long for one. Text is never shrunk below a size people can read from
 * their seats; what cannot be split is refused with the slide to change.
 *
 * @module outline/plan
 */
import {
	outlineSlideLayout,
	outlineSlideProblem,
	type OutlineLayout,
	type PresentationOutlineSlide,
} from '../../../automation/outline-slide';
import { DECK_DESIGNS, type DeckDesignName } from './deck-designs';
import type { DeckDesign } from './deck-design-types';
import { BEFORE, BODY, SIZE, splitFrames } from './deck-grid';
import { blocksHeight, fitSize, paginate, PX_PER_PT, type TextBlock } from './fit';
import { layoutTable, type TableLayout } from './table-layout';

/** Text of a bulleted list never gets smaller, points. */
const SMALLEST = 18;
const LIST_SIZES = [SIZE.body, 22, 20, SMALLEST];
const ASIDE_SIZES = [SIZE.takeaway, SMALLEST];
/** Text size of a list that runs over several slides. */
const CONTINUED = 20;

export interface PlannedSlide {
	layout: OutlineLayout;
	/** Position in the outline. Continued slides repeat it. */
	source: number;
	content: PresentationOutlineSlide;
	/** Points, for `content.bullets`. */
	listSize?: number;
	table?: TableLayout;
	/** The longest title of the slides this one belongs to, which all get the size it needs. */
	longestTitle?: string;
}

const oneLine = (text: string) => text.replace(/[\r\n]+/gu, ' ').trim();

const listBlocks = (bullets: readonly string[], size: number): TextBlock[] =>
	bullets.map((text) => ({ text, size, before: BEFORE, indent: 28 }));

const fits = (bullets: readonly string[], size: number, frame: { width: number; height: number }) =>
	fitSize([size], frame, (points) => listBlocks(bullets, points)) !== undefined;

/** Splits a list over as few slides as it needs, filled evenly. */
function splitList(bullets: readonly string[], where: string): { size: number; pages: string[][] } {
	const whole = fitSize(LIST_SIZES, BODY, (size) => listBlocks(bullets, size));
	if (whole) return { size: whole, pages: [[...bullets]] };
	const size = bullets.every((bullet) => fits([bullet], CONTINUED, BODY)) ? CONTINUED : SMALLEST;
	for (const bullet of bullets)
		if (!fits([bullet], size, BODY))
			throw new Error(
				`A bullet on ${where} is too long for a slide. Shorten "${bullet.slice(0, 40)}..." or move the detail to the notes`,
			);
	const gap = BEFORE * PX_PER_PT;
	const heights = bullets.map(
		(bullet) => blocksHeight(listBlocks([bullet], size), BODY.width)! + gap,
	);
	const pages = paginate(heights, BODY.height + gap).map((page) => page.map((i) => bullets[i]!));
	return { size, pages };
}

function planSlide(
	slide: PresentationOutlineSlide,
	layout: OutlineLayout,
	source: number,
	design: DeckDesign,
): PlannedSlide[] {
	const where = `slide ${source + 1}`;
	const bullets = (slide.bullets ?? []).map(oneLine);
	const { bullets: _bullets, notes: _notes, ...bare } = slide;
	const plan = (content: PresentationOutlineSlide, extra: Partial<PlannedSlide> = {}) => ({
		layout,
		source,
		content,
		...extra,
	});
	if (layout === 'closing') return [plan({ ...slide, ...(slide.bullets && { bullets }) })];
	const planned: PlannedSlide[] = [];
	let rest = bullets;
	if (slide.chart || slide.table) {
		const { aside, visual } = splitFrames(design);
		const size = fitSize(ASIDE_SIZES, aside, (points) => listBlocks(bullets, points));
		let beside = bullets.length;
		if (!size) while (beside && !fits(bullets.slice(0, beside), SMALLEST, aside)) beside--;
		rest = bullets.slice(beside);
		const extra = beside ? { listSize: size ?? SMALLEST } : {};
		const own = { ...slide, bullets: bullets.slice(0, beside) };
		if (slide.table) {
			const frame = beside ? visual : BODY;
			for (const table of layoutTable(slide.table, frame, where))
				planned.push(
					planned.length
						? plan({ ...bare, table: table.rows, bullets: [] }, { table })
						: plan({ ...own, table: table.rows }, { table, ...extra }),
				);
			// The takeaways stand beside the first rows. Rows that follow keep that width.
		} else planned.push(plan(own, extra));
	}
	if (rest.length) {
		const { size, pages } = splitList(rest, where);
		for (const page of pages) {
			const { table: _table, chart: _chart, ...text } = planned.length ? bare : slide;
			planned.push({
				layout: 'bullets',
				source,
				content: { ...text, bullets: page },
				listSize: size,
			});
		}
	}
	if (!planned.length) planned.push(plan(slide));
	if (planned.length === 1) return planned;
	const titled = (i: number) => `${slide.title} (${i + 1}/${planned.length})`;
	return planned.map((page, i) => ({
		...page,
		longestTitle: titled(i),
		...(i && { content: { ...page.content, title: titled(i) } }),
	}));
}

/**
 * The slides a deck built from `slides` has, in order. A long list or table takes several, each
 * naming the outline slide it came from.
 */
export function planPresentation(
	slides: readonly PresentationOutlineSlide[],
	theme: DeckDesignName = 'business',
): PlannedSlide[] {
	if (!Array.isArray(slides) || !slides.length || slides.length > 200)
		throw new Error('A presentation outline has 1 to 200 slides');
	const design = DECK_DESIGNS[theme];
	return slides.flatMap((slide, i) => {
		const problem = outlineSlideProblem(slide);
		if (problem) throw new Error(`Slide ${i + 1}: ${problem}`);
		return planSlide(slide, outlineSlideLayout(slide, i, slides.length), i, design);
	});
}
