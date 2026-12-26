/**
 * Ideas for a slide of text: the list in a framed page, in columns, and as SmartArt: a list, the
 * steps of a process, or a timeline.
 *
 * @module pptx/designer/rules/list
 */
import type { PptxThemeColorRef } from '../../core/types';
import type { SlideFacts } from '../facts';
import type { DesignFamily, DesignPlan } from '../types';
import { pageFrames, type PageFrame } from './frames';

const LAYOUT = 'urn:microsoft.com/office/officeart/2005/8/layout/';

interface DiagramChoice {
	family: DesignFamily;
	layout: string;
	/** Longest top-level item the shapes hold without tiny text. */
	maxLength: number;
	maxItems: number;
	/** Whether indented items under the others are drawn well. */
	hasLevels: boolean;
}

const DIAGRAMS: Record<'list' | 'process' | 'timeline', readonly DiagramChoice[]> = {
	list: [
		{ family: 'listSmartArt', layout: 'default', maxLength: 70, maxItems: 8, hasLevels: false },
		{ family: 'listSmartArt', layout: 'hList1', maxLength: 40, maxItems: 4, hasLevels: true },
		{ family: 'listSmartArt', layout: 'vList2', maxLength: 90, maxItems: 6, hasLevels: true },
	],
	process: [
		{ family: 'process', layout: 'process1', maxLength: 60, maxItems: 5, hasLevels: false },
		{ family: 'process', layout: 'chevron1', maxLength: 30, maxItems: 5, hasLevels: false },
		{ family: 'process', layout: 'process5', maxLength: 60, maxItems: 9, hasLevels: false },
	],
	timeline: [
		{ family: 'timeline', layout: 'hProcess11', maxLength: 60, maxItems: 7, hasLevels: false },
		{ family: 'timeline', layout: 'hChevron3', maxLength: 30, maxItems: 6, hasLevels: false },
	],
};

/** Fewest dated items that make a timeline. */
const MIN_DATES = 3;

function monthNames(language: string | undefined): string[] {
	let locale: Intl.DateTimeFormat;
	try {
		locale = new Intl.DateTimeFormat(language, { month: 'long', timeZone: 'UTC' });
	} catch {
		// Not a language tag the browser knows: the default language's months.
		locale = new Intl.DateTimeFormat(undefined, { month: 'long', timeZone: 'UTC' });
	}
	return Array.from({ length: 12 }, (_, month) =>
		locale.format(new Date(Date.UTC(2024, month, 1))).toLowerCase(),
	);
}

const DATE =
	/(?:^|\D)(?:1[5-9]|2[01])\d\d(?!\d)|\b\d{1,4}[./-]\d{1,2}(?:[./-]\d{1,4})?\b|\bQ[1-4]\b|\b\d{1,2}:\d\d\b/iu;

/** Whether most items (three at least) name a date, a year, a quarter or a time. */
export function isTimeline(items: readonly string[], language?: string): boolean {
	const months = monthNames(language);
	const dated = items.filter((item) => {
		if (DATE.test(item)) return true;
		// A month's name at the start, so that a word such as "may" in a sentence does not count.
		const [first = ''] = item.toLowerCase().split(/[\s.,:;-]+/u);
		return months.includes(first);
	});
	return dated.length >= MIN_DATES && dated.length > items.length / 2;
}

function framed(frame: PageFrame, elementId: string, columns?: number): DesignPlan {
	return {
		family: columns ? 'listColumns' : frame.family,
		variant: columns ? `${columns}-${frame.family}-${frame.variant}` : frame.variant,
		place: [
			...(frame.title ? [frame.title] : []),
			{ elementId, ...frame.content, columns, verticalAlign: columns ? 'top' : 'middle' },
		],
		decorate: frame.decorate,
	};
}

export function listPlans(facts: SlideFacts, color: PptxThemeColorRef): DesignPlan[] {
	const { body, paragraphs } = facts;
	if (!body || facts.isCover || facts.pictures.length > 0) return [];
	const frames = pageFrames(facts, color);
	const plans = frames.map((frame) => framed(frame, body.id));
	if (paragraphs.length >= 6) {
		plans.push(
			...frames
				.filter(({ family }) => family !== 'titlePanel')
				.map((frame) => framed(frame, body.id, 2)),
		);
	}

	const items = paragraphs.filter(({ level }) => level === 0);
	if (items.length < 2) return plans;
	const hasLevels = items.length < paragraphs.length;
	const kinds: Array<keyof typeof DIAGRAMS> = ['list'];
	if (
		isTimeline(
			items.map(({ text }) => text),
			facts.input.language,
		)
	)
		kinds.unshift('timeline');
	else if (items.length > 2 && items.every(({ isNumbered }) => isNumbered))
		kinds.unshift('process');
	const longest = Math.max(...items.map(({ text }) => text.length));
	const diagrams = kinds
		.flatMap((kind) => DIAGRAMS[kind])
		.filter(
			(choice) =>
				longest <= choice.maxLength &&
				items.length <= choice.maxItems &&
				(choice.hasLevels || !hasLevels),
		);
	for (const { family, layout } of diagrams) {
		for (const frame of frames) {
			if (frame.variant === 'right') continue;
			plans.push({
				...framed(frame, body.id),
				family,
				variant: `${layout}-${frame.variant}`,
				smartArt: { elementId: body.id, layoutId: `${LAYOUT}${layout}` },
			});
		}
	}
	return plans;
}
