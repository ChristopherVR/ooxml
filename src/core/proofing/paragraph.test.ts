import { expect, it } from 'vitest';
import { readParagraph } from './paragraph';

it('cuts a paragraph where its language changes, not at a space between', () => {
	const read = readParagraph(
		{
			id: 'p',
			stretches: [
				{ text: 'Good day', at: 0, language: 'en-GB' },
				{ text: ' ', at: 8, language: 'de-DE' },
				{ text: 'guten Tag', at: 9, language: 'de-DE' },
				{ text: '.', at: 18 },
			],
		},
		'en-US',
	);
	expect(read.text).toBe('Good day guten Tag.');
	expect(read.passages).toEqual([
		{ text: 'Good day ', language: 'en-GB', start: 0 },
		{ text: 'guten Tag.', language: 'de-DE', start: 9 },
	]);
});

it('puts one character in place of what is not checked and keeps its text to itself', () => {
	const read = readParagraph(
		{
			id: 'p',
			stretches: [
				{ text: 'See ', at: 0 },
				{ text: 'secret name', at: 4, skip: true },
				{ text: ' today', at: 15 },
				{ text: 'none', at: 21, language: 'x-none' },
			],
		},
		'en-US',
	);
	expect(read.text).toBe('See \uFFFC today\uFFFC');
	expect(read.passages.map((part) => part.text)).toEqual(['See \uFFFC today\uFFFC']);
	expect(read.place(read.text.indexOf('today'))).toBe(16);
});

it('finds the way back past text that was left out', () => {
	const read = readParagraph(
		{
			id: 'p',
			stretches: [
				{ text: 'te', at: 3 },
				{ text: 'st', at: 9 },
			],
		},
		'en-US',
	);
	expect(read.text).toBe('test');
	expect([0, 1, 2, 3].map((index) => read.place(index))).toEqual([3, 4, 9, 10]);
});
