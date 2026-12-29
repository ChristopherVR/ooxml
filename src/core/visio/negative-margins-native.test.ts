import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { layoutVisioText } from './text-block';
import native from './__fixtures__/negative-margins-native.json';

const url = new URL('./__fixtures__/negative-margins-native.vsdx', import.meta.url);
const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)));

// The letters of Courier New are 0.6 of its size wide.
const measure = (value: string, run: { fontSize: number }) => value.length * 0.6 * run.fontSize;

// Each name has the left and right margin, the left, right and first indent, whether the text runs from
// right to left, and its side. Its lines are recorded from their left to their right end, in inches.
it.each(Object.entries(native))('breaks and places lines as Visio does: %s', (name, expected) => {
	const { text } = pages[0]!.shapes.find(({ nameU }) => nameU === name)!;
	const placed = layoutVisioText(text, { measure }).lines.map((line) => {
		const { direction, horizontalAlign } = line.paragraph;
		const rtl = direction === 'rtl';
		const [low, high] = rtl
			? [text.width - line.end, text.width - line.start]
			: [line.start, line.end];
		// From right to left, "left" is the side the text starts at.
		const left = (horizontalAlign === 'right') !== rtl ? high - line.width : low;
		return [left, left + line.width];
	});
	expect(placed).toHaveLength(expected.length);
	// From right to left the space a line breaks at takes its place, 0.05 in.
	const off = text.paragraphs?.[0]?.direction === 'rtl' ? 0.07 : 0.02;
	for (const [index, [left, right]] of placed.entries()) {
		expect(Math.abs(left! - expected[index]![0]!)).toBeLessThan(off);
		expect(Math.abs(right! - expected[index]![1]!)).toBeLessThan(off);
	}
});

function labelLines(
	rtl: boolean,
	width: number,
	left: number,
	right: number,
	indentLeft: number,
	indentRight: number,
	indentFirst: number,
) {
	const name = `0 0 0 0 0 ${rtl ? 1 : 0} left`;
	const { text } = pages[0]!.shapes.find(({ nameU }) => nameU === name)!;
	return layoutVisioText(
		{
			...text,
			width,
			margins: { ...text.margins, left, right },
			paragraphs: [{ ...text.paragraphs![0]!, indentLeft, indentRight, indentFirst }],
		},
		{ measure },
	).lines;
}

// The same right-to-left label with a hanging indent, measured in Visio's PDF in inches.
it.each([
	[-0.3, 0, 0.2, 0, -0.4, [0.95, 0.45]],
	[0, -0.3, 0.2, 0, -0.4, [1.2, 0.2]],
	[-0.3, 0, -0.1, 0, 0, [0.95, 0.45]],
	[-0.3, 0, 0, -0.1, 0, [1.2, 0.2]],
	[0, -0.3, 0, -0.1, 0, [0.95, 0.45]],
	[-0.3, 0, 0.4, 0.2, -0.3, [0.7, 0.45, 0.2]],
	[0.1, 0.2, 0.4, 0.2, -0.3, [0.45, 0.2, 0.2, 0.2, 0.2]],
] as const)(
	'limits RTL indents using the named margins %s and %s (%s, %s, %s)',
	(left, right, indentLeft, indentRight, indentFirst, widths) => {
		const lines = labelLines(true, 1, left, right, indentLeft, indentRight, indentFirst);
		expect(lines.map((line) => line.width)).toEqual(
			widths.map((width) => expect.closeTo(width, 3)),
		);
	},
);

// First two line starts in inches, including cases on either side of Visio's indent limit.
it.each([
	[1, 0.1, 0.2, 0.4, 0.2, -0.3, 0.2, 0.5],
	[1, 0, 0.4, 0.2, 0.2, 0, 1, 1],
	[1, -0.25, 0.55, 0.4, 0.3, 0, 1.5, 1.5],
	[0.75, 0.13, 0.06, 0.21, 0.73, 0.15, 0.34, 0.34],
	[0.75, 0.22, 0.36, 0.65, 0.18, -0.25, 0.28, 0.53],
] as const)(
	'fits indents into a %s inch label with margins %s and %s',
	(width, left, right, indentLeft, indentRight, indentFirst, first, rest) => {
		const lines = labelLines(false, width, left, right, indentLeft, indentRight, indentFirst);
		expect(lines[0]!.start).toBeCloseTo(first, 3);
		expect(lines[1]!.start).toBeCloseTo(rest, 3);
	},
);
