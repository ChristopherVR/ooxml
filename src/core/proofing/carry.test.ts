import { expect, it } from 'vitest';
import { carryRanges } from './carry';

const range = (text: string, word: string) => {
	const start = text.indexOf(word);
	return { start, end: start + word.length };
};
const words = (text: string, ranges: readonly { start: number; end: number }[]) =>
	ranges.map(({ start, end }) => text.slice(start, end));

it('moves a range with the text before it and leaves one after the edit alone', () => {
	const before = 'one tset two fuor';
	const after = 'one more tset two fuor';
	const ranges = [range(before, 'one'), range(before, 'tset'), range(before, 'fuor')];
	expect(words(after, carryRanges(before, after, ranges))).toEqual(['one', 'tset', 'fuor']);
});

it('drops a range the edit changed or made longer', () => {
	const before = 'a tset b';
	const ranges = [range(before, 'tset')];
	expect(carryRanges(before, 'a test b', ranges)).toEqual([]);
	expect(carryRanges(before, 'a tsets b', ranges)).toEqual([]);
	expect(carryRanges(before, 'a xtset b', ranges)).toEqual([]);
	expect(carryRanges(before, 'a tset, b', ranges)).toEqual(ranges);
});

it('keeps ranges on both sides of a deletion', () => {
	const before = 'tset and more fuor';
	const after = 'tset fuor';
	const ranges = [range(before, 'tset'), range(before, 'more'), range(before, 'fuor')];
	expect(words(after, carryRanges(before, after, ranges))).toEqual(['tset', 'fuor']);
});
