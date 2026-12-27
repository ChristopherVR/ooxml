import { expect, it } from 'vitest';
import { setFontMeasures } from './font-measures';
import type { VisioTextRun } from './model';
import { eastAsian } from './run-measures';

const measured = (text: string, extra: Partial<VisioTextRun> = {}): VisioTextRun => {
	const run: VisioTextRun = {
		text,
		fontFamily: 'Calibri',
		fontSize: 1,
		color: '#000000',
		bold: false,
		italic: false,
		underline: false,
		...extra,
	};
	setFontMeasures([run], (value) => eastAsian(value, 'some'));
	return run;
};

it('takes the numbers of the face, or of the family where they are the same', () => {
	const share = (extra: Partial<VisioTextRun>) => measured('a', extra).ascent;
	expect(share({ fontFamily: ' ARIAL ' })).toBe(0.776);
	expect(share({ fontFamily: 'Arial', bold: true })).toBe(0.776);
	expect(share({ fontFamily: 'Arial', italic: true })).toBe(0.778);
	expect(share({ fontFamily: 'Times New Roman', bold: true, italic: true })).toBe(0.758);
});

it('leaves a font it does not know as it is', () => {
	const run = measured('漢', { fontFamily: 'constructor', position: 'subscript' });
	for (const key of ['ascent', 'eastAsianAscent', 'positionSize', 'positionShift'])
		expect(run).not.toHaveProperty(key);
});

it.each([
	['Arial', 0.65, 0.477, -0.138],
	['Calibri', 0.667, 0.3, -0.14],
	['Impact', 0.528, 0.391, -0],
])('raises and lowers the letters of %s as Visio does', (fontFamily, size, rise, drop) => {
	const high = measured('a', { fontFamily, position: 'superscript' });
	const low = measured('a', { fontFamily, position: 'subscript' });
	expect([high.positionSize, high.positionShift]).toEqual([size, rise]);
	expect([low.positionSize, low.positionShift]).toEqual([size, drop]);
});

// Each of these was recorded: `text-fonts-native.md`.
it.each([
	['漢', undefined, 0.859],
	['漢', 'Yu Gothic', 0.88],
	['漢', 'Arial', 0.859],
	['漢', 'Malgun Gothic', 0.8],
	['あ', 'Malgun Gothic', 0.859],
	['가', 'Yu Gothic', 0.8],
	['가', undefined, 0.8],
	['a', 'Yu Gothic', undefined],
])('takes %s in Calibri with the Asian font %s from the font Visio does', (text, font, ascent) => {
	const run = measured(text, font ? { asianFontFamily: font } : {});
	expect(run.eastAsianAscent).toBe(ascent);
});

it('takes Asian letters from the font of the run where that has them', () => {
	const run = measured('漢', { fontFamily: 'Yu Gothic', asianFontFamily: 'SimSun' });
	expect(run.eastAsianAscent).toBe(0.88);
});
