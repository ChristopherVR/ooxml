import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { layoutVisioText } from './text-block';
import native from './__fixtures__/negative-margins-native.json';

const url = new URL('./__fixtures__/negative-margins-native.vsdx', import.meta.url);
const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)));

// Each name has the left and right margin, the left, right and first indent, whether the text runs from
// right to left, and its side. Its lines are recorded from their left to their right end, in inches.
it.each(Object.entries(native))('breaks and places lines as Visio does: %s', (name, expected) => {
	const { text } = pages[0]!.shapes.find(({ nameU }) => nameU === name)!;
	// The letters of Courier New are 0.6 of its size wide.
	const measure = (value: string, run: { fontSize: number }) => value.length * 0.6 * run.fontSize;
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
