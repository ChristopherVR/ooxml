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
			[' abc ', 1.6, false],
			[SHALOM.slice(2), 1.6, true],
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
			SHALOM,
			' 12 a',
			'bc 34 ',
			SHALOM.slice(2),
			SHALOM.slice(0, 2),
		]);
	});

	/** The parts as one text, whose runs are at 1 and 1.6 in turn. */
	const ordered = (direction: 'ltr' | 'rtl', ...texts: string[]) =>
		visioScaleParts(
			texts.map((text, index) => ({ text, fontScale: 1 + (index % 2) * 0.6 }) as VisioTextRun),
			direction,
		).map(({ runs }) => runs.map((run) => run.text).join(''));

	it('runs only right-to-left letters from the right, as Visio does', () => {
		const OLAM = '\u05e2\u05d5\u05dc\u05dd';
		const MARHABA = '\u0645\u0631\u062d\u0628\u0627';
		// Each word stays where it is in a left-to-right paragraph, the full stop behind it.
		expect(ordered('ltr', `${SHALOM} `, `${OLAM}.`)).toEqual([SHALOM, ' ', OLAM, '.']);
		expect(ordered('rtl', `${SHALOM} `, `${OLAM}.`)).toEqual(['.', OLAM, ' ', SHALOM]);
		// Signs stay on their side of a number, Arabic digits are digits.
		expect(ordered('rtl', `${SHALOM} 7`, '%')).toEqual([' 7', '%', SHALOM]);
		expect(ordered('rtl', `${SHALOM} +97`, '2-5')).toEqual([' +97', '2-5', SHALOM]);
		expect(ordered('rtl', 'US', 'D.', SHALOM)).toEqual([SHALOM, 'US', 'D.']);
		expect(ordered('rtl', `${MARHABA} \u0661\u0662`, '\u0663')).toEqual([
			' \u0661\u0662',
			'\u0663',
			MARHABA,
		]);
		// The Arabic comma runs from the left; the semicolon, question mark and the mark U+200F do not.
		expect(ordered('ltr', MARHABA, `\u060c${MARHABA}`)).toEqual([MARHABA, '\u060c', MARHABA]);
		for (const mark of ['\u061b', '\u061f', '\u200f'])
			expect(ordered('ltr', MARHABA, `${mark}${MARHABA}`)).toEqual([`${mark}${MARHABA}`, MARHABA]);
	});

	it('takes right-to-left scripts beyond the first plane for letters, but no emoji', () => {
		const adlam = '\u{1e900}\u{1e901}';
		expect(ordered('ltr', adlam, `${adlam}\u{1f600}`)).toEqual([adlam, adlam, '\u{1f600}']);
		expect(visioScaleParts([{ text: `${adlam}\u{1f600}` } as VisioTextRun], 'ltr')).toMatchObject([
			{ rtl: true, start: 0, end: 4 },
			{ rtl: false, start: 4, end: 6 },
		]);
	});

	it('joins neighbours of one scale and keeps the runs themselves', () => {
		const runs = ['Red ', 'and ', 'blue'].map((text) => ({ text, fontScale: 0.6 }) as VisioTextRun);
		const [part, ...rest] = visioScaleParts(runs, 'ltr');
		expect(rest).toEqual([]);
		expect(part!.runs.every((run, index) => run === runs[index])).toBe(true);
	});
});
