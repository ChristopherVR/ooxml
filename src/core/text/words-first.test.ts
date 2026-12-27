import { describe, expect, it } from 'vitest';

import { diffWordsFirst, wordParts } from './words-first';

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
