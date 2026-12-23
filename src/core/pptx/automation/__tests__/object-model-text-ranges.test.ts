import { describe, expect, it } from 'vitest';

import type { PptxElementWithText, TextSegment } from '../../index';
import { plainText } from '../object-model/model/text-pieces';
import { replaceSpan } from '../object-model/model/text-ranges';

const run = (text: string, more: Partial<TextSegment> = {}): TextSegment => ({
	text,
	style: {},
	...more,
});
const box = (...textSegments: TextSegment[]) =>
	({ type: 'text', textSegments }) as unknown as PptxElementWithText;
const fields = (element: PptxElementWithText) =>
	(element.textSegments ?? []).filter(({ fieldType }) => fieldType).length;

describe('replacing text beside a field without text', () => {
	const page = () => box(run('Page '), run('', { fieldType: 'slidenum' }), run(' of 9'));

	it('keeps the field at either end of the span', () => {
		const before = page();
		replaceSpan(before, { start: 0, end: 5 }, 'Slide ');
		expect([plainText(before), fields(before)]).toEqual(['Slide  of 9', 1]);
		const after = page();
		replaceSpan(after, { start: 5, end: 8 }, '/');
		expect([plainText(after), fields(after)]).toEqual(['Page / 9', 1]);
	});

	it('replaces it inside the span and with the whole text', () => {
		const inside = page();
		replaceSpan(inside, { start: 4, end: 6 }, '-');
		expect(fields(inside)).toBe(0);
		const all = box(run('Page '), run('', { fieldType: 'slidenum' }));
		replaceSpan(all, undefined, 'x');
		expect([plainText(all), fields(all)]).toEqual(['x', 0]);
	});

	it('keeps it after a part that is all the characters', () => {
		const element = box(run('Page '), run('', { fieldType: 'slidenum' }));
		replaceSpan(element, { start: 0, end: 5 }, 'Slide ');
		expect([plainText(element), fields(element)]).toEqual(['Slide ', 1]);
	});

	it('does not split text with a phonetic guide', () => {
		const element = box(run('base', { rubyText: 'guide' }));
		expect(() => replaceSpan(element, { start: 1, end: 2 }, 'x')).toThrow('phonetic');
	});
});
