import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { setFontMeasures } from './font-measures';

const file = new URL('./__fixtures__/second-font-native.vsdx', import.meta.url);
const { pages } = await parseVsdx(readFileSync(file));
const runOf = (name: string) =>
	pages[0]!.shapes.find((shape) => shape.name === name)!.text.runs[0]!;

it('reads the font Visio takes for a missing one', () => {
	// The first text has 0 in both cells, which is no font, not the first one of the drawing.
	expect(pages[0]!.shapes.map(({ name, text }) => [name, text.runs[0]!.fallbackFont])).toEqual([
		['No other font', undefined],
		['Complex script font', 'Times New Roman'],
		['Asian font first', 'Courier New'],
		['Asian font the same', 'Times New Roman'],
		['Own font installed', 'Courier New'],
		['Bold and italic', 'Times New Roman'],
		['Cyrillic', 'Times New Roman'],
	]);
	expect(runOf('Complex script font').fontFamily).toBe('No Such Font');
});

it('measures the lines of a missing font by the one that is drawn', () => {
	const ascent = (fontFamily: string, fallbackFont?: string) => {
		const run = { ...runOf('Cyrillic'), fontFamily, ...(fallbackFont ? { fallbackFont } : {}) };
		if (!fallbackFont) delete run.fallbackFont;
		setFontMeasures([run], () => false);
		return run.ascent;
	};
	expect(ascent('No Such Font')).toBe(ascent('Calibri'));
	expect(ascent('No Such Font', 'Times New Roman')).toBe(ascent('Times New Roman'));
	expect(ascent('Arial', 'Times New Roman')).toBe(ascent('Arial'));
	expect(ascent('Times New Roman')).not.toBe(ascent('Calibri'));
});
