import { expect, it } from 'vitest';
import { wrapStyledRuns } from './wrap-styled-runs';

const measure = (text: string) => [...text].length;
const strings = (lines: { text: string }[][]) =>
	lines.map((line) => line.map((run) => run.text).join(''));

it('keeps words crossing style boundaries together and does not mutate input', () => {
	const runs = [
		{ text: 'a Hel', bold: true },
		{ text: 'lo world', bold: false },
	];
	const original = structuredClone(runs);
	const lines = wrapStyledRuns(runs, 5, measure);
	expect(strings(lines)).toEqual(['a', 'Hello', 'world']);
	expect(lines[1]).toEqual([
		{ text: 'Hel', bold: true },
		{ text: 'lo', bold: false },
	]);
	expect(runs).toEqual(original);
});

it('measures combined fragments to retain kerning at word boundaries', () => {
	const lines = wrapStyledRuns([{ text: 'A V' }], 2, (text) => (text === 'A V' ? 2 : text.length));
	expect(strings(lines)).toEqual(['A V']);
});

it('retains explicit blank lines and treats nonbreaking spaces as part of a word', () => {
	expect(strings(wrapStyledRuns([{ text: '\na\r\n\nb\n' }], 10, measure))).toEqual([
		'',
		'a',
		'',
		'b',
		'',
	]);
	expect(strings(wrapStyledRuns([{ text: 'a\u00a0b c' }], 2, measure))).toEqual(['a\u00a0b', 'c']);
});

it('splits oversized words only when requested and keeps graphemes intact', () => {
	const runs = [{ text: 'ab😀e\u0301cd', color: 'red' }];
	expect(strings(wrapStyledRuns(runs, 2, measure))).toEqual(['ab😀e\u0301cd']);
	const lines = wrapStyledRuns(runs, 2, measure, { breakWords: true });
	expect(strings(lines)).toEqual(['ab', '😀', 'e\u0301', 'cd']);
	expect(lines.flat().every((run) => run.color === 'red')).toBe(true);
});

it('keeps one grapheme spanning several styles together even if it overflows a line', () => {
	const runs = [
		{ text: 'aक', color: 'red' },
		{ text: 'ि👩', color: 'blue' },
		{ text: '\u200d', color: 'green' },
		{ text: '🚀b', color: 'red' },
	];
	const lines = wrapStyledRuns(runs, 1, measure, { breakWords: true });
	expect(strings(lines)).toEqual(['a', 'कि', '👩‍🚀', 'b']);
	expect(lines[1]).toEqual([
		{ text: 'क', color: 'red' },
		{ text: 'ि', color: 'blue' },
	]);
	expect(lines[2]?.map((run) => run.color)).toEqual(['blue', 'green', 'red']);
});

it('allows one oversized grapheme and trims separators at automatic line edges', () => {
	expect(
		strings(wrapStyledRuns([{ text: '  abc   de  ' }], 2, measure, { breakWords: true })),
	).toEqual(['ab', 'c', 'de']);
	expect(strings(wrapStyledRuns([{ text: '😀' }], 0, measure, { breakWords: true }))).toEqual([
		'😀',
	]);
});

const JAPANESE = { noStart: '。', noEnd: '「' };

it('keeps a Japanese voicing mark with its styled base across an East Asian break', () => {
	const lines = wrapStyledRuns([{ text: 'か' }, { text: '\u3099あ' }], 1, measure, {
		eastAsianBreaks: () => JAPANESE,
		breakWords: true,
	});
	expect(strings(lines)).toEqual(['か\u3099', 'あ']);
});

it('asks for the East Asian breaks of a run once, however many words it holds', () => {
	let asked = 0;
	const text = 'word 漢字 '.repeat(200);
	const eastAsianBreaks = () => (asked++, JAPANESE);
	wrapStyledRuns([{ text }, { text }], 40, measure, { eastAsianBreaks });
	expect(asked).toBe(2);
});

it('measures one long line in proportion to its length', () => {
	const measured = (text: string) => {
		let characters = 0;
		const lines = wrapStyledRuns(
			[{ text }],
			1e9,
			(content) => ((characters += content.length), content.length),
			{ eastAsianBreaks: () => JAPANESE },
		);
		expect(strings(lines)).toEqual([text]);
		return characters / text.length;
	};
	expect(measured('漢'.repeat(8_000))).toBeLessThan(10);
	expect(measured('漢'.repeat(16_000))).toBeLessThan(10);
	// Latin words measure whole lines up to a length no slide line reaches.
	expect(measured('word '.repeat(4_000).trim())).toBeLessThan(60);
});

it('breaks a long line where measuring it from its start would', () => {
	const advance = (text: string) =>
		[...text].reduce((sum, character) => sum + (character === 'i' ? 1 : 2), 0);
	const word = 'mint ';
	const lines = strings(wrapStyledRuns([{ text: word.repeat(500) }], 1_000, advance));
	const each = advance(word);
	expect(lines[0]).toBe(word.repeat(Math.floor((1_000 + 2) / each)).trim());
});

it('keeps words whole in a line without room when it may not break them', () => {
	expect(strings(wrapStyledRuns([{ text: 'one two' }], -10, measure))).toEqual(['one', 'two']);
});
