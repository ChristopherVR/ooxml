import { expect, it } from 'vitest';
import { readFindings, readWords } from './answers';

const found = (text: string, ranges: [number, number][]) =>
	readFindings(
		text,
		ranges.map(([start, end]) => ({ start, end, kind: 'grammar' })),
	).map(({ start, end }) => text.slice(start, end));

it('drops a finding that starts or ends inside a character', () => {
	expect(
		found('a \u{1F600} b', [
			[2, 3],
			[3, 5],
			[2, 4],
		]),
	).toEqual(['\u{1F600}']);
	expect(
		found('cafe\u0301 x', [
			[0, 4],
			[0, 5],
		]),
	).toEqual(['cafe\u0301']);
	expect(
		found('\u{1F469}\u200D\u{1F467} x', [
			[0, 2],
			[3, 5],
			[0, 5],
		]),
	).toEqual(['\u{1F469}\u200D\u{1F467}']);
	expect(
		found('\u{1F44D}\u{1F3FD} x', [
			[0, 2],
			[0, 4],
		]),
	).toEqual(['\u{1F44D}\u{1F3FD}']);
});

it('offers no suggestion that would take away what stands for unchecked text', () => {
	const [finding] = readFindings('she \uFFFC go', [
		{ start: 0, end: 8, kind: 'grammar', suggestions: ['she goes'] },
	]);
	expect(finding).toMatchObject({ start: 0, end: 8, suggestions: [] });
});

it('keeps only suggestions that are one line of text, and markup as text', () => {
	const answer = { teh: ['a\nb', 'x'.repeat(2_000), '\uFFFC', '<b>the</b>', 'the'] };
	expect(readWords(['teh', 'constructor'], answer)).toEqual([['<b>the</b>', 'the'], null]);
});
