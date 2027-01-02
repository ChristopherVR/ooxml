import { expect, it } from 'vitest';
import type { VisioParagraph, VisioShape, VisioTextRun } from '../model';
import { visioFormatChanges, visioMaxFormatChanges } from './text-format-changes';
import { visioFormattedSpansShape, type VisioFormattedSpan } from './text-range-format';

const run = (text: string, extra: Partial<VisioTextRun> = {}): VisioTextRun => ({
	text,
	bold: false,
	italic: false,
	underline: false,
	fontFamily: 'Arial',
	fontSize: 12 / 72,
	color: '#000000',
	...extra,
});
function shape(...runs: VisioTextRun[]): VisioShape {
	const plainText = runs.map((item) => item.text).join('');
	let start = 0;
	const paragraphs = plainText.split('\n').map((line): VisioParagraph => {
		const paragraph: VisioParagraph = {
			start,
			end: start + line.length,
			horizontalAlign: 'left',
			indentLeft: 0,
			indentRight: 0,
			indentFirst: 0,
			spaceBefore: 0,
			spaceAfter: 0,
			lineSpacing: { kind: 'multiple', value: 1.2 },
			direction: 'ltr',
		};
		start += line.length + 1;
		return paragraph;
	});
	const margins = { left: 0, right: 0, top: 0, bottom: 0 };
	return { text: { ...run(''), margins, plainText, runs, paragraphs } } as unknown as VisioShape;
}

it('sends one command for neighbours that want the same, and none for what is there', () => {
	const spans: VisioFormattedSpan[] = [
		{ start: 0, end: 2, patch: { bold: true, italic: false, fontColor: '#FF0000' } },
		{ start: 2, end: 5, patch: { bold: true, italic: false, fontColor: '#000000' } },
	];
	expect(visioFormatChanges(shape(run('abcde')), spans)).toEqual([
		{ start: 0, end: 2, patch: { fontColor: '#FF0000' } },
		{ start: 0, end: 5, patch: { bold: true } },
	]);
	expect(visioFormatChanges(shape(run('abcde', { bold: true })), spans.slice(1))).toEqual([]);
	// A shape that had no text has no run either.
	expect(visioFormatChanges(shape(), spans.slice(1))).toEqual([
		{ start: 2, end: 5, patch: { bold: true } },
	]);
});

it('keeps what only looks the same: a theme colour, and a colour that is transparent', () => {
	const theme = { fontColor: '#000000', fontColorTheme: { slot: 'dark1' } } as never;
	expect(visioFormatChanges(shape(run('a')), [{ start: 0, end: 1, patch: theme }])).toEqual([
		{ start: 0, end: 1, patch: theme },
	]);
	const black = [{ start: 0, end: 1, patch: { fontColor: '#000000' } }];
	expect(visioFormatChanges(shape(run('a', { opacity: 0.5 })), black)).toEqual(black);
});

it('formats paragraphs that follow each other in one go, empty ones too', () => {
	const spans: VisioFormattedSpan[] = [
		{ start: 0, end: 1, patch: {}, paragraph: { horizontalAlign: 'center', bulletStyle: 0 } },
		{ start: 2, end: 2, patch: {}, paragraph: { horizontalAlign: 'center', bulletStyle: 0 } },
		{ start: 3, end: 4, patch: {}, paragraph: { bulletStyle: 1, bulletText: '' } },
	];
	const text = shape(run('a\n\nb'));
	expect(visioFormatChanges(text, spans)).toEqual([
		{ start: 0, end: 2, patch: { horizontalAlign: 'center' } },
		{ start: 3, end: 4, patch: { bulletStyle: 1, bulletText: '' } },
	]);
	const { paragraphs } = visioFormattedSpansShape(text, spans).text;
	expect(paragraphs!.map((item) => [item.horizontalAlign, item.bullet?.text])).toEqual([
		['center', undefined],
		['center', undefined],
		['left', '•'],
	]);
});

it('takes fewer commands for a drawing with many shapes, which each of them reads', () => {
	const drawing = (count: number, inside = 0) => {
		const plain = { children: [] };
		const group = { children: Array.from({ length: inside }, () => plain) };
		return { pages: [{ shapes: Array.from({ length: count }, () => group) }] } as never;
	};
	expect(
		[1, 600, 2000, 20_000, 90_000].map((count) => visioMaxFormatChanges(drawing(count))),
	).toEqual([100, 100, 30, 3, 1]);
	expect(visioMaxFormatChanges(drawing(1000, 1))).toBe(30);
});
