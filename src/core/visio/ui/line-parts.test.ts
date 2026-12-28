import { describe, expect, it } from 'vitest';
import type { VisioTextRun } from '../model';
import { isPlainLine, placeVisioLine, type VisioLineBox } from './line-parts';

const HEBREW = '\u05d0\u05d1';
const run = (text: string, extra: Partial<VisioTextRun> = {}): VisioTextRun => ({
	text,
	fontFamily: 'Arial',
	fontSize: 1,
	color: '#000000',
	bold: false,
	italic: false,
	underline: false,
	...extra,
});
/** Every character is 1 wide, in a line of 20 that starts at 100. */
const place = (runs: string | VisioTextRun[], line: Partial<VisioLineBox> = {}) =>
	placeVisioLine(
		{
			runs: typeof runs === 'string' ? [run(runs)] : runs,
			align: 'left',
			direction: 'ltr',
			last: false,
			left: 100,
			room: 20,
			tabs: { stops: [], origin: 0, spacing: 5 },
			...line,
		},
		(text) => text.length,
	);
const drawn = (...args: Parameters<typeof place>) =>
	place(...args).map((part) => [part.runs.map((each) => each.text).join(''), part.x, part.width]);

describe('placeVisioLine', () => {
	it('puts text at the tab stops and leaves the tabs out', () => {
		const stops = [
			{ position: 8, align: 'left' as const },
			{ position: 18, align: 'decimal' as const },
		];
		const tabs = { stops, origin: -1, spacing: 5 };
		expect(drawn('ab\tcd\t10.25', { tabs })).toEqual([
			['ab', 100, 2],
			['cd', 107, 2],
			['10.25', 115, 5],
		]);
		expect(drawn('\t\t')).toEqual([]);
	});

	it('moves an aligned line with its tabs as a whole', () => {
		expect(drawn('ab\tcd', { align: 'center' }).map(([, x]) => x)).toEqual([106.5, 111.5]);
		expect(drawn('ab\tcd', { align: 'right' }).map(([, x]) => x)).toEqual([113, 118]);
	});

	it('measures the stops of a right-to-left line from the right', () => {
		expect(drawn(`ab\tcd${HEBREW}`, { direction: 'rtl' })).toEqual([
			['ab', 118, 2],
			['cd', 113, 2],
			[HEBREW, 111, 2],
		]);
	});

	it('widens only what comes after the last tab', () => {
		const [first, second] = place('a b\tc d', { align: 'justify' });
		expect(first).toMatchObject({ x: 100, width: 3, wordSpacing: 0 });
		expect(second).toMatchObject({ x: 105, width: 15, wordSpacing: 12 });
		expect(drawn('a b\tc d', { align: 'justify', last: true })[1]).toEqual(['c d', 105, 3]);
		// The last line of a distributed paragraph is spread too, but not after its last letter.
		expect(place('a\tbcd', { align: 'distributed', last: true })[1]).toMatchObject({
			x: 105,
			width: 15,
			letterSpacing: 6,
		});
	});

	it('counts a letter with its marks once', () => {
		const [part] = place('e\u0301b', { align: 'distributed', room: 13 });
		expect(part!.letterSpacing).toBe(10);
	});

	it('keeps a line that is wider than its room at the edge it starts from', () => {
		expect(drawn('abcdef', { room: 4, align: 'distributed' })).toEqual([['abcdef', 100, 6]]);
		expect(drawn(HEBREW, { room: 1, direction: 'rtl', align: 'right' })).toEqual([[HEBREW, 99, 2]]);
	});

	it('places a line of many blocks in linear time', () => {
		const text = `a${HEBREW} `.repeat(20_000);
		const started = performance.now();
		expect(place(text, { align: 'distributed', direction: 'rtl' })).toHaveLength(40_001);
		expect(performance.now() - started).toBeLessThan(1500);
	});

	it('tells which lines a browser can place itself', () => {
		const plain = (value: VisioTextRun, align: VisioLineBox['align'] = 'left') =>
			isPlainLine({ runs: [value], align });
		expect(plain(run('ab c'))).toBe(true);
		expect(plain(run('ab c'), 'justify')).toBe(true);
		expect(plain(run('ab c'), 'distributed')).toBe(false);
		expect(plain(run('a\tb'))).toBe(false);
		expect(plain(run(`a${HEBREW}`))).toBe(false);
		expect(plain(run('ab', { fontScale: 0.8 }))).toBe(false);
	});
});
