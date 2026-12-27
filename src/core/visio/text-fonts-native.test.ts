import { readFileSync } from 'node:fs';
import { beforeAll, expect, it } from 'vitest';
import { designTextWidthEm } from '../text/font-metrics/advance-width';
import type { VisioDocument } from './model';
import { parseVsdx } from './parser';
import { layoutVisioText } from './text-block';
import { visioTextExtents } from './text-extent';
import { assertViewableDocument } from './ui/scene-validation';
import { copySnapshotScene } from './ui/snapshot-scene';
import recorded from './__fixtures__/text-fonts-native.json';

let drawing: VisioDocument;
beforeAll(async () => {
	const url = new URL('./__fixtures__/text-fonts-native.vsdx', import.meta.url);
	drawing = await parseVsdx(new Uint8Array(readFileSync(url)));
});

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

it('knows the fonts of a text in one font only where it raises or lowers letters', () => {
	const runs = (page: number) => drawing.pages[page]!.shapes[0]!.text.runs;
	const plain = Object.keys(recorded).indexOf('superscript in Arial');
	expect(runs(plain).some((run) => run.positionSize === 0.65)).toBe(true);
	expect(runs(0).every((run) => run.positionSize === undefined && run.ascent! > 0.7)).toBe(true);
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
