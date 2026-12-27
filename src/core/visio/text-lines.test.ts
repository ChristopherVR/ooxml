import { afterEach, describe, expect, it, vi } from 'vitest';
import type { VisioTextRun } from './model';
import { breakVisioLines } from './text-lines';

const run = (text: string, extra: Partial<VisioTextRun> = {}): VisioTextRun => ({
	text,
	fontFamily: 'Arial',
	fontSize: 1,
	color: '#000',
	bold: false,
	italic: false,
	underline: false,
	...extra,
});
/** Every character is one wide; the room is half a character more than `width`. */
const wrap = (runs: VisioTextRun | VisioTextRun[], width: number, rtl = false) => {
	const list = [runs].flat();
	return breakVisioLines(list, {
		room: () => width + 0.5,
		measure: (text) => [...text].length,
		mark: list.at(-1)!,
		rtl,
	});
};
const texts = (runs: VisioTextRun | VisioTextRun[], width: number, rtl = false) =>
	wrap(runs, width, rtl).map((line) => line.runs.map((item) => item.text).join(''));

it.each([
	['hyphen', 'aaa-bbb', ['aaa-', 'bbb']],
	['slash', 'aaa/bbb', ['aaa/', 'bbb']],
	['backslash', 'aaa\\bbb', ['aaa\\', 'bbb']],
	['dashes', 'aaa\u2013bb\u2014cc', ['aaa\u2013', 'bb\u2014', 'cc']],
	['en space', 'aaaa\u2002bbb', ['aaaa\u2002', 'bbb']],
])('breaks after a %s', (_name, text, lines) => {
	expect(texts(run(text), 4)).toEqual(lines);
});

it.each(['.', ',', ':', '_', '?', '\u00a0', '\u2010', '\u2011', '\u200b', '\u3000'])(
	'does not break after %j',
	(mark) => {
		expect(texts(run(`a bb${mark}cc`), 5)).toEqual(['a ', `bb${mark}cc`]);
	},
);

it('shows a soft hyphen only at the end of its line, and only where it has room', () => {
	expect(texts(run('aaa\u00adbbb'), 9)).toEqual(['aaabbb']);
	expect(texts(run('aaa\u00adbbb'), 4)).toEqual(['aaa-', 'bbb']);
	expect(texts(run('aaa\u00adbbb'), 3)).toEqual(['aaa', 'bbb']);
});

it('keeps a word whole over a change of format', () => {
	expect(texts([run('aa bb'), run('cc dd', { bold: true })], 5)).toEqual(['aa ', 'bbcc ', 'dd']);
});

it('breaks between ideographs in Japanese and Chinese text only, by their line rules', () => {
	const text = '漢字漢字漢字';
	for (const language of [1041, 2052, 1028])
		expect(texts(run(`nn ${text}`, { language }), 5)).toEqual(['nn 漢字', '漢字漢字']);
	for (const language of [undefined, 1033, 1042])
		expect(texts(run(`nn ${text}`, language ? { language } : {}), 7)).toEqual(['nn ', text]);
	// A full stop does not start a line, an opening bracket does not end one, Hangul is one word.
	expect(texts(run('漢字漢字。漢', { language: 1041 }), 4)).toEqual(['漢字漢', '字。漢']);
	expect(texts(run('漢字漢（字', { language: 1041 }), 4)).toEqual(['漢字漢', '（字']);
	expect(texts(run('nn 한국어', { language: 1041 }), 4)).toEqual(['nn ', '한국어']);
});

it('lets spaces hang and leaves them out of the width', () => {
	const [first, second] = wrap(run('aaa    bbb  '), 4);
	expect(first).toMatchObject({ width: 3, hanging: 4 });
	expect(second).toMatchObject({ width: 3, hanging: 2 });
});

it('cuts a word wider than the line without splitting surrogate pairs', () => {
	expect(texts(run('a😀bc'), 2)).toEqual(['a😀', 'bc']);
	expect(texts(run('x abcdef'), 4)).toEqual(['x ', 'abcd', 'ef']);
	expect(texts(run('ab'), 0)).toEqual(['a', 'b']);
});

it('moves a tab to the next line together with the word after it', () => {
	const lines = breakVisioLines([run('a\tbcd')], {
		room: () => 2.5,
		measure: (text) => text.length,
		tabs: [{ position: 1.2, align: 'left' }],
		mark: run(''),
	});
	expect(lines.map((line) => line.runs[0]!.text)).toEqual(['a', '\tb', 'cd']);
});

it('takes the largest size on a line, spaces and paragraph mark included', () => {
	const sizes = (runs: VisioTextRun[], width = 9) => wrap(runs, width).map((line) => line.size);
	expect(sizes([run('a'), run(' ', { fontSize: 3 }), run('b')])).toEqual([3]);
	expect(sizes([run('aa bb'), run('', { fontSize: 4 })], 3)).toEqual([1, 4]);
	expect(sizes([run('a\u2028\u2028'), run('b', { fontSize: 2 })])).toEqual([1, 1, 2]);
});

// Visio 16, each character as the fifth of a line with room for four, then as the fourth.
it('keeps the characters Visio does from the start and the end of a line', () => {
	const starts = (mark: string, language: number) =>
		texts(run(`漢漢漢漢${mark}漢`, { language }), 4)[1]![0] === mark;
	const ends = (mark: string, language: number) =>
		texts(run(`漢漢漢${mark}漢漢`, { language }), 4)[0]!.endsWith(mark);
	const both = (marks: string, language: number, test: typeof starts) =>
		[...marks].map((mark) => test(mark, language));
	const none = (length: number) => Array<boolean>(length).fill(false);
	// Japanese: Word's sets.
	expect(both('％・々ゝ。、', 1041, starts)).toEqual(none(6));
	expect(both('～…ゃー', 1041, starts)).toEqual([true, true, true, true]);
	expect(both('￥＄（「', 1041, ends)).toEqual(none(4));
	// Chinese: one set for all its languages, and not Word's.
	for (const language of [2052, 1028, 3076, 5124, 4100]) {
		expect(starts('％', language)).toBe(true);
		expect(both('～｜…―。，', language, starts)).toEqual(none(6));
		expect(ends('＄', language)).toBe(true);
		expect(both('￥￡（《．·', language, ends)).toEqual(none(6));
	}
});

it('moves a yen sign to the next line with the digits after it, which part from each other', () => {
	expect(texts(run('ああああ￥１００', { language: 1041 }), 5)).toEqual(['ああああ', '￥１００']);
	expect(texts(run('ああああ１００', { language: 1041 }), 5)).toEqual(['ああああ１', '００']);
	expect(texts(run('ああ￥１２３４５６７', { language: 1041 }), 5)).toEqual([
		'ああ￥１２',
		'３４５６７',
	]);
});

describe('Thai text', () => {
	const thai = { language: 1054 };
	afterEach(() => vi.unstubAllGlobals());

	it('breaks between words where its language is Thai, and next to other letters', () => {
		const text = 'ภาษาไทยเป็นภาษา';
		expect(texts(run(text, thai), 12)).toEqual(['ภาษาไทยเป็น', 'ภาษา']);
		expect(texts(run(text), 12)).toEqual(['ภาษาไทยเป็นภ', 'าษา']);
		expect(texts([run('ภาษาไทย', thai), run('เป็นภาษา', { ...thai, bold: true })], 12)).toEqual([
			'ภาษาไทยเป็น',
			'ภาษา',
		]);
		expect(texts(run('abcภาษา', thai), 5)).toEqual(['abc', 'ภาษา']);
	});

	it('does not break after a slash, but after a hyphen', () => {
		expect(texts(run('aaaaa 12/2569', thai), 9)).toEqual(['aaaaa ', '12/2569']);
		expect(texts(run('aaaaa 12-2569', thai), 9)).toEqual(['aaaaa 12-', '2569']);
		expect(texts(run('aaaaa 12/2569'), 9)).toEqual(['aaaaa 12/', '2569']);
	});

	it('is one word per run of letters without a word segmenter', () => {
		vi.stubGlobal('Intl', { ...Intl, Segmenter: undefined });
		expect(texts(run('ก ภาษาไทย', thai), 7)).toEqual(['ก ', 'ภาษาไทย']);
	});
});

// Visio 16: "aaaaa     bbb" in a right-to-left paragraph is "aaaaa " and "    bbb".
it('hangs one space after a word of a right-to-left paragraph and moves the next ones', () => {
	expect(texts(run('aaaaa     bbb'), 5, true)).toEqual(['aaaaa ', '    ', 'bbb']);
	expect(texts(run('aaaaa     bbb'), 7, true)).toEqual(['aaaaa  ', '   bbb']);
	expect(texts(run('aaaaa     bbb'), 7)).toEqual(['aaaaa     ', 'bbb']);
});
