import { describe, expect, it } from 'vitest';

import { changedWordAt, diffWordsFirst, isSplitInto, wordParts } from './words-first';

const apply = (base: string, next: string): string => {
	let [text, end] = ['', 0];
	for (const { start, end: to, text: added } of diffWordsFirst(base, next)) {
		text += base.slice(end, start) + added;
		end = to;
	}
	return text + base.slice(end);
};

describe('diffWordsFirst', () => {
	it('keeps a word whatever is around it now', () => {
		const changes = diffWordsFirst('one two three', 'one two\nthree four');
		expect(changes.map(({ start, end, text }) => [start, end, text])).toStrictEqual([
			[7, 8, '\n'],
			[13, 13, ' four'],
		]);
	});

	it.each([
		// Spaces that are still there were not changed.
		['one ', 'one  two', [[4, 4, ' two']]],
		// More words, and fewer, beside a word that changed.
		[
			'gamma',
			'new gamme',
			[
				[0, 0, 'new '],
				[0, 5, 'gamme'],
			],
		],
		[
			'150',
			'125 units',
			[
				[0, 3, '125'],
				[3, 3, ' units'],
			],
		],
		[
			'beta 2024',
			'20712',
			[
				[0, 5, ''],
				[5, 9, '20712'],
			],
		],
		[
			'50%',
			'60% off',
			[
				[0, 3, '60%'],
				[3, 3, ' off'],
			],
		],
		// Which one it is cannot be told, or all of them are.
		['gamma', 'one two', [[0, 5, 'one two']]],
		['two\nthree', 'twothree', [[0, 9, 'twothree']]],
	])('tells a changed word from what is beside it: %j to %j', (base, next, expected) => {
		const changes = diffWordsFirst(base, next);
		expect(changes.map(({ start, end, text }) => [start, end, text])).toStrictEqual(expected);
	});

	it('keeps more words than spaces', () => {
		// By letters and spaces alone, two spaces staying are as good as one word staying.
		const kept = diffWordsFirst('a  b  c', 'x a b c').every(
			({ start, end }) => !/[abc]/u.test('a  b  c'.slice(start, end)),
		);
		expect(kept).toBe(true);
	});

	it.each([
		['', 'one'],
		['one', ''],
		['one two', 'two one'],
		['a, b; c', 'a b\nc d'],
		['\n\n', '\n one \n'],
	])('makes the other text: %j to %j', (base, next) => {
		expect(apply(base, next)).toBe(next);
	});
});

describe('changedWordAt', () => {
	it.each([
		['epsilon', ['new', 'epsilom'], 1],
		['2024', ['about', '19'], 1],
		['gamma', ['12', 'delta'], 1],
		['gamma', ['one', 'two'], -1],
	])('finds which of the words %s became: %j', (old, words, place) => {
		expect(changedWordAt(old, words)).toBe(place);
	});

	it('knows a word that was split', () => {
		expect(isSplitInto('notebook', ['note', 'book'])).toBe(true);
		expect(isSplitInto('notebook', ['note', 'page'])).toBe(false);
	});
});

describe('wordParts', () => {
	it('tells a changed word from what is around it', () => {
		expect(wordParts(' delta', '\nFelta')).toStrictEqual([
			{ fromStart: 0, fromEnd: 1, toStart: 0, toEnd: 1 },
			{ fromStart: 1, fromEnd: 6, toStart: 1, toEnd: 6 },
			{ fromStart: 6, fromEnd: 6, toStart: 6, toEnd: 6 },
		]);
	});

	it.each([
		['one two', 'three'],
		['one', ''],
		[' ', 'one'],
	])('is empty when it is not one word on both sides: %j and %j', (was, now) => {
		expect(wordParts(was, now)).toStrictEqual([]);
	});
});
