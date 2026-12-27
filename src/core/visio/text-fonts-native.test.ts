import { readFileSync } from 'node:fs';
import { afterAll, beforeAll, expect, it } from 'vitest';
import { designTextWidthEm } from '../text/font-metrics/advance-width';
import type { VisioDocument } from './model';
import { parseVsdx } from './parser';
import { layoutVisioText } from './text-block';
import { setVisioTextMeasurer, visioTextExtents } from './text-extent';
import { assertViewableDocument } from './ui/scene-validation';
import { eastAsian } from './run-measures';
import { copySnapshotScene } from './ui/snapshot-scene';
import recorded from './__fixtures__/text-fonts-native.json';

let drawing: VisioDocument;
beforeAll(async () => {
	const url = new URL('./__fixtures__/text-fonts-native.vsdx', import.meta.url);
	drawing = await parseVsdx(new Uint8Array(readFileSync(url)));
	// The recorded Asian letters are one em wide in each of their fonts.
	setVisioTextMeasurer({
		tolerance: 0.001,
		width: (text, { fontSize, letterSpacing = 0 }) =>
			[...text].every(eastAsian) ? [...text].length * (fontSize + letterSpacing) : undefined,
	});
});
afterAll(() => setVisioTextMeasurer(undefined));

/** Each page has one text; its parts are recorded as text, font size and baseline, in points. */
it.each(Object.entries(recorded).map(([name, expected], page) => ({ name, expected, page })))(
	'puts lines that mix fonts, and raised and lowered letters, where Visio does: $name',
	({ expected, page }) => {
		const { text } = drawing.pages[page]!.shapes[0]!;
		const { height, lines, top } = layoutVisioText(text, {
			// Widths decide only the breaks here: what the tables lack is as wide as an average letter.
			measure: (value, { fontFamily, bold, fontSize, positionSize = 1 }) =>
				(designTextWidthEm(value, fontFamily, bold) ??
					value.length * (fontFamily === 'Courier New' ? 0.6 : 0.5)) *
				fontSize *
				positionSize,
		});
		const parts = lines.flatMap((line) =>
			line.runs.map((run) => ({
				text: run.text.trim(),
				size: run.fontSize * (run.positionSize ?? 1) * 72,
				baseline: (top + line.baseline - run.fontSize * (run.positionShift ?? 0)) * 72,
			})),
		);
		// The PDF writes a part per font used, so Asian letters are parts of their own there.
		for (const [content, size, baseline] of expected.parts as [string, number, number][]) {
			const [part] = parts
				.filter((item) => item.text.includes(content))
				.sort((a, b) => Math.abs(a.baseline - baseline) - Math.abs(b.baseline - baseline));
			expect(part, content).toBeDefined();
			// A tenth of a point: the PDF Visio writes rounds its sizes and positions by up to this much.
			expect(Math.abs(part!.size - size)).toBeLessThan(0.1);
			expect(Math.abs(part!.baseline - baseline)).toBeLessThan(0.1);
		}
		const margins = text.margins.top + text.margins.bottom;
		expect((height + margins) * 72).toBeCloseTo(expected.height, 1);
		if ('width' in expected)
			expect(visioTextExtents(text).width()! * 72).toBeCloseTo(expected.width, 0);
	},
);

it('leaves a line with a font it does not know as high as in one font', () => {
	const { text } = drawing.pages[0]!.shapes[0]!;
	const { ascent: _, ...unknown } = text.runs[1]!;
	const runs = [
		{ ...text.runs[0]!, text: 'a ' },
		{ ...unknown, text: 'b' },
	];
	const one = { ...text, plainText: 'a b', runs, paragraphs: [] };
	expect(layoutVisioText(one, { measure: () => 0.1 }).height * 72).toBeCloseTo(24, 6);
});

it('looks the font of a text in one font up only where it raises or lowers letters', () => {
	const runs = (name: string) =>
		drawing.pages[Object.keys(recorded).indexOf(name)]!.shapes[0]!.text.runs;
	expect(runs('superscript in Arial').some((run) => run.positionSize === 0.65)).toBe(true);
	const mixed = runs('a word in another font');
	expect(mixed.every((run) => run.positionSize === undefined && run.ascent! > 0.7)).toBe(true);
	expect(runs('one font').some((run) => run.ascent !== undefined)).toBe(false);
});

it('keeps them in the copy that is printed, and refuses numbers no font has', () => {
	const copy = copySnapshotScene(drawing);
	assertViewableDocument(copy);
	for (const [index, page] of drawing.pages.entries())
		for (const [at, run] of page.shapes[0]!.text.runs.entries()) {
			const { asianFontFamily: _, ...kept } = run;
			expect(copy.pages[index]!.shapes[0]!.text.runs[at]).toEqual(kept);
		}
	copy.pages[0]!.shapes[0]!.text.runs[0]!.ascent = 1e9;
	expect(() => assertViewableDocument(copy)).toThrow('font measure');
});
