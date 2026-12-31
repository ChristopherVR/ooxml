/**
 * What one slide of a presentation outline can hold, and the layout it gets. The schema that
 * checks a draft (`outline-input.ts`) and the deck builder (`pptx/core/outline`) share these rules,
 * so a draft that passes review can be built.
 */
export const OUTLINE_THEMES = [
	'business',
	'editorial',
	'midnight',
	'forest',
	'vivid',
	'minimal',
] as const;
export type OutlineTheme = (typeof OUTLINE_THEMES)[number];

export const OUTLINE_LAYOUTS = [
	'cover',
	'section',
	'bullets',
	'comparison',
	'figures',
	'quote',
	'chart',
	'table',
	'process',
	'closing',
] as const;
export type OutlineLayout = (typeof OUTLINE_LAYOUTS)[number];

export const CHART_TYPES = ['bar', 'column', 'line', 'area', 'pie', 'doughnut'] as const;
export const NUMBER_FORMATS = ['number', 'currency', 'percent', 'fraction'] as const;

export interface OutlineChart {
	type: (typeof CHART_TYPES)[number];
	/** Stacks the series of a bar, column or area chart. */
	stacked?: boolean | undefined;
	categories: readonly string[];
	series: readonly { name: string; values: readonly number[] }[];
	/** `percent` shows 42 as 42%, `fraction` shows 0.42 as 42%. */
	format?: (typeof NUMBER_FORMATS)[number] | undefined;
	/** The symbol written before a currency amount, `$` when omitted. */
	currency?: string | undefined;
	/** Shows 4,200,000 as 4.2M or 4,200K. The data keeps its full values. */
	scale?: 'thousands' | 'millions' | undefined;
	/** The series, or the category of a single series, that keeps its colour while others recede. */
	highlight?: string | undefined;
}

export interface OutlineColumn {
	heading: string;
	bullets: readonly string[];
}
export interface OutlineFigure {
	value: string;
	label: string;
	detail?: string | undefined;
}
export interface OutlineStep {
	title: string;
	detail?: string | undefined;
	/** A date or period, for a timeline. */
	when?: string | undefined;
}

export interface PresentationOutlineSlide {
	/** Chosen from the content when omitted (`outlineSlideLayout`). */
	layout?: OutlineLayout | undefined;
	title: string;
	/** Under the title of a cover, section or closing slide. */
	subtitle?: string | undefined;
	/** Author, date or contact line at the foot of a cover or closing slide. */
	byline?: string | undefined;
	/** An editable list. Beside a chart or table it becomes a column of takeaways. */
	bullets?: readonly string[] | undefined;
	notes?: string | undefined;
	/** An editable table with column headings in its first row. */
	table?: readonly (readonly string[])[] | undefined;
	/** A native PowerPoint chart. One number per category in each series. */
	chart?: OutlineChart | undefined;
	/** Two columns to compare. */
	columns?: readonly OutlineColumn[] | undefined;
	/** One to four key figures. */
	figures?: readonly OutlineFigure[] | undefined;
	quote?: { text: string; attribution?: string | undefined } | undefined;
	/** Three to six steps of a process or timeline. */
	steps?: readonly OutlineStep[] | undefined;
}

const VISUALS = {
	chart: 'chart',
	table: 'table',
	columns: 'comparison',
	figures: 'figures',
	quote: 'quote',
	steps: 'process',
} as const satisfies Record<string, OutlineLayout>;
type Visual = keyof typeof VISUALS;

const visualsOf = (slide: PresentationOutlineSlide) =>
	(Object.keys(VISUALS) as Visual[]).filter((key) => slide[key] !== undefined);

/**
 * The layout of slide `index` of `count`. Content decides. A slide with a title and nothing to
 * show opens the deck, closes it, or divides it.
 */
export function outlineSlideLayout(
	slide: PresentationOutlineSlide,
	index: number,
	count: number,
): OutlineLayout {
	if (slide.layout) return slide.layout;
	const [visual] = visualsOf(slide);
	if (visual) return VISUALS[visual];
	if (slide.bullets?.length) return 'bullets';
	if (index === 0) return 'cover';
	return slide.byline !== undefined || (index === count - 1 && count > 2) ? 'closing' : 'section';
}

function chartProblem(chart: OutlineChart): string | undefined {
	const { type, categories, series, highlight, format } = chart;
	if (series.some(({ values }) => values.length !== categories.length))
		return 'Each series needs one numeric value per category';
	const values = series.flatMap((s) => [...s.values]);
	if (type === 'pie' || type === 'doughnut') {
		if (series.length > 1) return `A ${type} chart shows one series. Use stacked columns for more`;
		if (categories.length > 6)
			return `A ${type} chart has up to 6 parts. Combine the smallest as Other, or use a bar chart`;
		if (values.some((value) => value < 0) || !values.some((value) => value > 0))
			return `A ${type} chart needs parts of a whole, with no negative values`;
	}
	if (chart.stacked && !['bar', 'column', 'area'].includes(type))
		return 'Only bar, column and area charts can be stacked';
	if (chart.stacked && series.length < 2) return 'A stacked chart needs at least two series';
	if (type === 'area' && series.length > 1 && !chart.stacked)
		return 'Several areas hide each other. Set stacked when they add up, or use a line chart';
	if (format === 'fraction' && values.some((value) => Math.abs(value) > 10))
		return 'The fraction format shows 0.42 as 42%. Use percent for values such as 42';
	if (highlight !== undefined) {
		const names = series.length > 1 ? series.map((s) => s.name) : categories;
		if (!names.includes(highlight))
			return `Highlight names one ${series.length > 1 ? 'series' : 'category'} of the chart exactly`;
	}
	return undefined;
}

/** Why a slide cannot be built as asked, or `undefined`. Sizes and types are the schema's. */
export function outlineSlideProblem(slide: PresentationOutlineSlide): string | undefined {
	const visuals = visualsOf(slide);
	const [visual] = visuals;
	const { layout } = slide;
	if (visuals.length > 1)
		return `Use one table or chart per slide, or one of columns, figures, quote and steps. This one has ${visuals.join(' and ')}`;
	if (slide.bullets?.length && visual && visual !== 'chart' && visual !== 'table')
		return `Bullets go on their own slide, or beside a chart or table. Move them out of the slide with ${visual}`;
	if (layout) {
		const needs = visualFor(layout);
		if (needs && visual !== needs) return `The ${layout} layout needs ${needs}`;
		if (layout === 'bullets' && !slide.bullets?.length) return 'The bullets layout needs bullets';
		if (!needs && visual) return `The ${layout} layout has no room for ${visual}. Leave layout out`;
		if ((layout === 'cover' || layout === 'section') && slide.bullets?.length)
			return `The ${layout} layout shows a title and subtitle. Put the bullets on the next slide`;
	}
	const plain = visual || (slide.bullets?.length && layout !== 'closing');
	if (plain && (slide.subtitle || slide.byline))
		return 'A subtitle or byline belongs on a cover, section or closing slide';
	return slide.chart && chartProblem(slide.chart);
}

function visualFor(layout: OutlineLayout): Visual | undefined {
	return (Object.keys(VISUALS) as Visual[]).find((key) => VISUALS[key] === layout);
}
