import { expect, it } from 'vitest';
import { lettersOf, textEdits, type TextEdit } from './story-text';

const letters = (text: string) => lettersOf([{ text, format: {} }] as never);
const edited = (before: string, after: string, edits: readonly TextEdit[]): string =>
	edits.reduceRight(
		(text, { from, to, start, stop }) =>
			text.slice(0, from) + after.slice(start, stop) + text.slice(to),
		before,
	);
const editsOf = (before: string, after: string, anchor = 1) =>
	textEdits(letters(before), letters(after), anchor);

it('makes the new text of the old one, whatever they are', () => {
	let seed = 3;
	const random = (below: number) => (seed = (seed * 48271) % 2147483647) % below;
	const some = () =>
		Array.from(
			{ length: random(14) },
			() => ['a', 'b', 'c', '\u{1F600}', '\u{1F601}'][random(5)],
		).join('');
	for (let round = 0; round < 2000; round++) {
		const [before, after] = [some(), some()];
		for (const anchor of [1, 8]) {
			const edits = editsOf(before, after, anchor);
			expect(edited(before, after, edits), `${before} to ${after}`).toBe(after);
			edits.forEach(({ from }, index) => {
				if (index) expect(from).toBeGreaterThan(edits[index - 1]!.to);
			});
		}
	}
});

it('leaves the letters between two edits, where there are enough of them', () => {
	expect(editsOf('x middle y', '1 middle 2')).toEqual([
		{ from: 0, to: 1, start: 0, stop: 1 },
		{ from: 9, to: 10, start: 9, stop: 10 },
	]);
	expect(editsOf('x middle y', '1 middle 2', 9)).toHaveLength(1);
	expect(editsOf('same', 'same')).toEqual([]);
});

it('takes a letter of two halves, and an object, as one', () => {
	expect(editsOf('a\u{1F600}b', 'a\u{1F601}b')).toEqual([{ from: 1, to: 3, start: 1, stop: 3 }]);
	const pieces = [{ text: 'a', format: {} }, { object: '{"long":1}' }] as never;
	expect(textEdits(lettersOf(pieces), ['a'], 1)).toEqual([{ from: 1, to: 2, start: 1, stop: 1 }]);
});

it('replaces a long text of which nothing stays, without a long search', () => {
	const [before, after] = ['a'.repeat(200_000), 'b'.repeat(200_000)];
	expect(editsOf(before, after)).toEqual([{ from: 0, to: 200_000, start: 0, stop: 200_000 }]);
});
