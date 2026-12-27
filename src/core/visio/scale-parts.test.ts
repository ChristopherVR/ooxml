import { describe, expect, it } from 'vitest';
import type { VisioTextRun } from './model';
import { visioScaleParts } from './scale-parts';

const SHALOM = '\u05e9\u05dc\u05d5\u05dd';
/** Characters 2 to 9 are expanded, as in the boxes measured in Visio 16. */
const parts = (text: string, direction: 'ltr' | 'rtl') =>
	visioScaleParts(
		[text.slice(0, 2), text.slice(2, 9), text.slice(9)].map(
			(value, index) => ({ text: value, ...(index === 1 && { fontScale: 1.6 }) }) as VisioTextRun,
		),
		direction,
	).map(({ scale, rtl, runs }) => [runs.map((run) => run.text).join(''), scale, rtl]);

describe('visioScaleParts', () => {
	it('keeps left-to-right text as it is in a right-to-left paragraph', () => {
		const expected = [
			['xx', 1, false],
			['xxx yyy', 1.6, false],
			['yyyy abc.', 1, false],
		];
		expect(parts('xxxxx yyyyyyy abc.', 'rtl')).toEqual(expected);
		expect(parts('xxxxx yyyyyyy abc.', 'ltr')).toEqual(expected);
	});

	it('orders mixed text from the direction of the paragraph', () => {
		const text = `${SHALOM} abc ${SHALOM}`;
		expect(parts(text, 'rtl')).toEqual([
			[SHALOM, 1, true],
			[' ', 1.6, true],
			['abc', 1.6, false],
			[`${SHALOM.slice(2)} `, 1.6, true],
			[SHALOM.slice(0, 2), 1, true],
		]);
		expect(parts(text, 'ltr')).toEqual([
			[SHALOM.slice(2), 1.6, true],
			[SHALOM.slice(0, 2), 1, true],
			[' abc ', 1.6, false],
			[SHALOM, 1, true],
		]);
	});

	it('keeps numbers with the words beside them', () => {
		const text = `${SHALOM} 12 abc 34 ${SHALOM}`;
		expect(parts(text, 'rtl').map(([value]) => value)).toEqual([
			` ${SHALOM}`,
			'12 a',
			'bc 34',
			`${SHALOM.slice(2)} `,
			SHALOM.slice(0, 2),
		]);
	});

	it('joins neighbours of one scale and keeps the runs themselves', () => {
		const runs = ['Red ', 'and ', 'blue'].map((text) => ({ text, fontScale: 0.6 }) as VisioTextRun);
		const [part, ...rest] = visioScaleParts(runs, 'ltr');
		expect(rest).toEqual([]);
		expect(part!.runs.every((run, index) => run === runs[index])).toBe(true);
	});
});
