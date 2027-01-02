import type { VisioShape } from '../../../visio/model';
import { readVisioTextHtml, visioTextHtml } from '../../../visio/text-clipboard';
import { visioFormattedSpansShape } from '../../../visio/ui/text-range-format';
import type { SecurityCase } from '../case';

const FORMAT = { fontFamily: 'Arial', fontSize: 1 / 6, color: '#000000', italic: false };
const LAYOUT = {
	horizontalAlign: 'left',
	indentLeft: 0,
	indentRight: 0,
	indentFirst: 0,
	spaceBefore: 0,
	spaceAfter: 0,
	lineSpacing: { kind: 'multiple', value: 1.2 },
	direction: 'ltr',
};
/** A shape with `count` lines of one letter, every other one bold. */
const lines = (count: number): VisioShape => {
	const at = Array.from({ length: count }, (_, index) => index);
	const text = {
		...FORMAT,
		margins: {},
		plainText: 'a\n'.repeat(count),
		runs: at.map((index) => ({ ...FORMAT, text: 'a\n', bold: index % 2 === 0, underline: false })),
		paragraphs: at.map((index) => ({ ...LAYOUT, start: index * 2, end: index * 2 + 1 })),
	};
	return { text } as unknown as VisioShape;
};

export const cases: readonly SecurityCase[] = [
	{
		name: 'copying text with a format on each line takes time by its length, not by its square',
		limits: { ms: 3000, heapMb: 512 },
		run: () => {
			const count = 60_000;
			const html = visioTextHtml(lines(count), 0, count * 2);
			return html.split('font-weight:bold').length - 1;
		},
		expected: 30_000,
	},
	{
		name: 'pasted markup with a format on each letter is laid over a text in one pass',
		limits: { ms: 3000, heapMb: 512 },
		run: () => {
			const html = '<span style="font-family:Arial">a</span>b'.repeat(12_000);
			const { text, spans } = readVisioTextHtml(html, { first: true, last: true })!;
			const { text: plain } = lines(1);
			const shape = {
				text: { ...plain, plainText: text, runs: [{ ...plain.runs[0]!, text }] },
			} as unknown as VisioShape;
			return visioFormattedSpansShape(shape, spans).text.runs.length;
		},
		expected: 24_000,
	},
];
