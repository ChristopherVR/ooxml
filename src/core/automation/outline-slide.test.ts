import { describe, expect, it } from 'vitest';
import { validateDocumentDraft } from './outline-input';

const check = (slide: object, deck: object = {}) =>
	validateDocumentDraft({ type: 'pptx', ...deck, slides: [{ title: 'A', ...slide }] });
const chart = (extra: object = {}) => ({
	chart: {
		type: 'column',
		categories: ['May', 'June'],
		series: [{ name: 'Orders', values: [26, 43] }],
		...extra,
	},
});
const two = [
	{ name: 'A', values: [1, 2] },
	{ name: 'B', values: [3, 4] },
];

describe('presentation drafts', () => {
	it.each([
		[{ subtitle: 'S', byline: 'B' }],
		[{ layout: 'closing', bullets: ['Next'], subtitle: 'S' }],
		[{ figures: [{ value: '42%', label: 'Share' }] }],
		[{ quote: { text: 'Yes' } }],
		[{ steps: [{ title: 'a' }, { title: 'b' }, { title: 'c', when: 'May' }] }],
		[{ ...chart({ highlight: 'June', format: 'percent' }), bullets: ['Takeaway'] }],
		[chart({ type: 'area', stacked: true, series: two, highlight: 'B' })],
		[chart({ type: 'pie' })],
	])('accepts %j', (slide) => {
		expect(() => check(slide)).not.toThrow();
	});

	it.each([
		[{ figures: [] }, /figures/u],
		[{ figures: Array.from({ length: 5 }, () => ({ value: '1', label: 'x' })) }, /figures/u],
		[{ columns: [{ heading: 'One', bullets: ['a'] }] }, /columns/u],
		[{ steps: [{ title: 'a' }, { title: 'b' }] }, /steps/u],
		[{ quote: { text: 'Yes' }, bullets: ['a'] }, /Bullets go on their own slide/u],
		[{ quote: { text: 'Yes' }, table: [['a']] }, /one table or chart/u],
		[{ layout: 'cover', bullets: ['a'] }, /next slide/u],
		[{ layout: 'chart' }, /needs chart/u],
		[{ layout: 'section', table: [['a']] }, /no room/u],
		[{ bullets: ['a'], subtitle: 'S' }, /belongs on a cover/u],
		[chart({ highlight: 'July' }), /Highlight names one category/u],
		[chart({ stacked: true }), /at least two/u],
		[chart({ type: 'line', stacked: true, series: two }), /can be stacked/u],
		[chart({ type: 'area', series: two }), /hide each other/u],
		[chart({ type: 'pie', series: two }), /one series/u],
		[chart({ type: 'pie', series: [{ name: 'A', values: [-1, 2] }] }), /negative/u],
		[chart({ format: 'fraction' }), /percent for values/u],
		[{ shape: 'x' }, /Unrecognized/u],
	] as [object, RegExp][])('refuses %j', (slide, message) => {
		expect(() => check(slide)).toThrow(message);
	});

	it('knows six themes', () => {
		expect(() => check({}, { theme: 'midnight' })).not.toThrow();
		expect(() => check({}, { theme: 'neon' })).toThrow(/theme/u);
	});
});
