import { expect, it } from 'vitest';
import type { VisioParagraph, VisioText } from './model';
import { layoutVisioText } from './text-block';

const text = (
	plainText: string,
	paragraph: Partial<VisioParagraph> = {},
	box: Partial<VisioText> = {},
): VisioText => ({
	plainText,
	runs: [
		{
			text: plainText,
			fontFamily: 'Arial',
			fontSize: 1,
			color: '#000',
			bold: false,
			italic: false,
			underline: false,
		},
	],
	paragraphs: [
		{
			start: 0,
			end: plainText.length,
			horizontalAlign: 'left',
			indentLeft: 0,
			indentRight: 0,
			indentFirst: 0,
			spaceBefore: 0,
			spaceAfter: 0,
			lineSpacing: { kind: 'multiple', value: 1.2 },
			direction: 'ltr',
			...paragraph,
		},
	],
	fontFamily: 'Arial',
	fontSize: 1,
	color: '#000',
	horizontalAlign: 'left',
	verticalAlign: 'top',
	transform: [1, 0, 0, 1, 0, 0],
	width: 10.5,
	height: 5,
	margins: { left: 0, right: 0, top: 0, bottom: 0 },
	...box,
});
const measure = (value: string) => value.length;
const layout = (value: VisioText) => layoutVisioText(value, { measure });
const contents = (value: VisioText) =>
	layout(value).lines.map((line) => line.runs.map((run) => run.text).join(''));

it('measures the indents of a right-to-left paragraph from the right, but not the margins', () => {
	const indents = { indentLeft: 1, indentRight: 2, indentFirst: 0.5 };
	const margins = { left: 0.25, right: 0.125, top: 0, bottom: 0 };
	const edges = (direction: 'ltr' | 'rtl') =>
		layout(text('aaaa bbbb', { ...indents, direction }, { margins })).lines.map((line) => [
			line.start,
			line.end,
		]);
	expect(edges('ltr')).toEqual([
		[1.75, 8.375],
		[1.25, 8.375],
	]);
	expect(edges('rtl')).toEqual([
		[1.625, 8.25],
		[1.125, 8.25],
	]);
});

it('drops hanging spaces from a line that is not anchored at its start', () => {
	const value = 'aaaaaaaa  bbbb \u2002';
	expect(contents(text(value))).toEqual(['aaaaaaaa  ', 'bbbb \u2002']);
	expect(contents(text(value, { horizontalAlign: 'right' }))).toEqual(['aaaaaaaa', 'bbbb']);
	expect(contents(text('   ', { horizontalAlign: 'center' }))).toEqual(['']);
	expect(contents(text(value, { direction: 'rtl' }))).toEqual(['aaaaaaaa', 'bbbb']);
});

it('does not report a text that just fits as too tall', () => {
	const lineSpacing = { kind: 'multiple', value: 1.1 } as const;
	const tall = (height: number) =>
		layout(text('a\u2028b\u2028c', { lineSpacing }, { height })).overflows;
	expect(1.1 + 1.1 + 1.1).toBeGreaterThan(3.3);
	expect(tall(3.3)).toBe(false);
	expect(tall(3.29)).toBe(true);
});
