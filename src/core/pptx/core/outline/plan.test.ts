import { describe, expect, it } from 'vitest';
import type { PresentationOutlineSlide } from '../../../automation/outline-slide';
import { blocksHeight } from './fit';
import { BODY } from './deck-grid';
import { planPresentation } from './plan';

const layouts = (slides: PresentationOutlineSlide[]) =>
	planPresentation(slides).map((slide) => slide.layout);
const sentence = 'One point that explains a single thing in enough words to need two lines on it';

describe('layout choice', () => {
	it('reads the content and the position of a slide', () => {
		expect(
			layouts([
				{ title: 'Cover' },
				{ title: 'Part one' },
				{ title: 'List', bullets: ['a'] },
				{ title: 'Quote', quote: { text: 'Yes' } },
				{ title: 'Thank you' },
			]),
		).toEqual(['cover', 'section', 'bullets', 'quote', 'closing']);
		expect(layouts([{ title: 'Cover' }, { title: 'Part one' }])).toEqual(['cover', 'section']);
		expect(layouts([{ title: 'List', bullets: ['a'] }])).toEqual(['bullets']);
	});

	it('follows an explicit layout', () => {
		expect(layouts([{ title: 'A', layout: 'section' }])).toEqual(['section']);
		expect(() => planPresentation([{ title: 'A', layout: 'quote' }])).toThrow(/needs quote/u);
	});
});

describe('long content', () => {
	it('continues a long list on evenly filled slides at 18 pt or more', () => {
		const bullets = Array.from({ length: 14 }, (_, i) => `${i + 1}. ${sentence} ${sentence}`);
		const plan = planPresentation([{ title: 'Long', bullets, notes: 'Once' }]);
		expect(plan.length).toBeGreaterThan(1);
		expect(plan.flatMap((slide) => slide.content.bullets)).toEqual(bullets);
		expect(plan[1]?.content.title).toBe(`Long (2/${plan.length})`);
		expect(plan.map((slide) => slide.content.notes)).toEqual([
			'Once',
			...plan.slice(1).map(() => undefined),
		]);
		for (const { content, listSize } of plan) {
			expect(listSize).toBeGreaterThanOrEqual(18);
			expect(content.bullets!.length).toBeGreaterThan(2);
			const blocks = content.bullets!.map((text) => ({
				text,
				size: listSize!,
				before: 14,
				indent: 28,
			}));
			expect(blocksHeight(blocks, BODY.width)).toBeLessThanOrEqual(BODY.height);
		}
	});

	it('moves takeaways that do not fit beside a chart to the next slide', () => {
		const chart = {
			type: 'line' as const,
			categories: ['a', 'b'],
			series: [{ name: 's', values: [1, 2] }],
		};
		const bullets = Array.from({ length: 12 }, (_, i) => `${i} ${sentence}`);
		const plan = planPresentation([{ title: 'Chart', chart, bullets }]);
		expect(plan.map((slide) => slide.layout).slice(0, 2)).toEqual(['chart', 'bullets']);
		expect(plan[1]?.content.chart).toBeUndefined();
		expect(plan.flatMap((slide) => slide.content.bullets)).toEqual(bullets);
	});

	it('repeats the headings of a table that continues', () => {
		const table = [
			['Risk', 'Effect'],
			...Array.from({ length: 9 }, (_, i) => [`R${i}`, `${sentence} ${sentence}`.slice(0, 160)]),
		];
		const long = table.map((row) => [...row, ...row.slice(1), ...row.slice(1)]);
		const plan = planPresentation([{ title: 'Risks', table: long }]);
		expect(plan.length).toBeGreaterThan(1);
		for (const slide of plan) {
			expect(slide.content.table?.[0]).toEqual(long[0]);
			expect(slide.table!.size).toBeGreaterThanOrEqual(12);
			const total = slide.table!.rowHeights.reduce((sum, height) => sum + height, 0);
			expect(total).toBeLessThanOrEqual(BODY.height);
		}
		expect(plan.flatMap((slide) => slide.content.table!.slice(1))).toEqual(long.slice(1));
	});

	it('refuses a single point longer than a slide', () => {
		expect(() => planPresentation([{ title: 'A', bullets: [`${sentence} `.repeat(25)] }])).toThrow(
			/slide 1 is too long/u,
		);
	});
});

it('right-aligns columns of numbers and tells them from text', () => {
	const [slide] = planPresentation([
		{
			title: 'T',
			table: [
				['Name', 'Cost', 'Share', 'Due'],
				['A', '$1,200', '12%', '12 Nov'],
				['B', '-', '(3.5)', 'n/a'],
			],
		},
	]);
	expect(slide?.table?.numeric).toEqual([false, true, true, false]);
});
