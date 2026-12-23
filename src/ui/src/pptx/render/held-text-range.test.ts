import { describe, expect, it } from 'vitest';

import { followTextRange } from './held-text-range';

/** The text that the lines of `held`, found in `before`, are in `after`. */
function follow(before: string, held: string, after: string): string | undefined {
	const start = before.indexOf(held);
	const range = followTextRange(before, after, { start, end: start + held.length });
	return range && after.slice(range.start, range.end);
}

const TEXT = 'One\nTwo\nThree\nFour';

describe('followTextRange', () => {
	it('gives the range back as it was in the same text', () => {
		expect(followTextRange(TEXT, TEXT, { start: 5, end: 6 })).toEqual({ start: 5, end: 6 });
	});

	it.each([
		['a line added above', 'New\nOne\nTwo\nThree\nFour', 'Two'],
		['a line taken out above', 'Two\nThree\nFour', 'Two'],
		['typing above', 'One and more\nTwo\nThree\nFour', 'Two'],
		['a line split above', 'O\nne\nTwo\nThree\nFour', 'Two'],
		['a line added below', 'One\nTwo\nNew\nThree\nFour', 'Two'],
		['typing below', 'One\nTwo\nThree\nFour!', 'Two'],
		['typing above and below', 'One!\nTwo\nThree\nFour!', 'Two'],
		['typing in it', 'One\nTwo and more\nThree\nFour', 'Two and more'],
		['typing before it', 'One\nNot Two\nThree\nFour', 'Not Two'],
		['its text deleted', 'One\n\nThree\nFour', ''],
	])('follows the line past %s', (_, after, expected) => {
		expect(follow(TEXT, 'Two', after)).toBe(expected);
	});

	it.each([
		['deleted', 'One\nThree\nFour'],
		['rewritten', 'One\nAnother line\nThree\nFour'],
		['split', 'One\nT\nwo\nThree\nFour'],
		['joined with the one above', 'OneTwo\nThree\nFour'],
		['deleted with all the others', ''],
		['there twice', 'One\nTwo\nTwo\nThree\nFour'],
	])('does not guess when the line was %s', (_, after) => {
		expect(follow(TEXT, 'Two', after)).toBeUndefined();
	});

	it('follows several lines as long as nothing came between them', () => {
		expect(follow(TEXT, 'Two\nThree', 'New\nOne\nTwo\nThree\nFour')).toBe('Two\nThree');
		expect(follow(TEXT, 'Two\nThree', 'One\nTwo\nThree more\nFour')).toBe('Two\nThree more');
		expect(follow(TEXT, 'Two\nThree', 'One\nTwo\nNew\nThree\nFour')).toBeUndefined();
		expect(follow(TEXT, 'Two\nThree', 'One\nThree\nFour')).toBeUndefined();
	});

	it('leaves out a line that the range only reaches the start of', () => {
		const range = followTextRange(TEXT, `New\n${TEXT}`, { start: 4, end: 8 });
		expect(range).toEqual({ start: 8, end: 11 });
	});

	it('does not guess among empty lines', () => {
		expect(followTextRange('A\n\nB', 'A\n\n\nB', { start: 2, end: 2 })).toBeUndefined();
		expect(followTextRange('A\n\nB', 'A\n\n\nB', { start: 3, end: 3 })).toEqual({
			start: 4,
			end: 5,
		});
	});
});
