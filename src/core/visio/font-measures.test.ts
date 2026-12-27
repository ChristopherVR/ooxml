import { expect, it } from 'vitest';
import { setFontMeasures } from './font-measures';
import type { VisioTextRun } from './model';
import { eastAsian, fontPieces } from './run-measures';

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
	setFontMeasures([run], eastAsian);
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
	for (const key of ['ascent', 'hanAscent', 'positionSize', 'positionShift'])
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

// Han, kana with punctuation, Hangul. `text-fonts-native.vsdx` has the first nine; the rest follow the
// same rules, in fonts that were recorded for the table.
it.each([
	['Calibri', undefined, [0.859, 0.859, 0.8]],
	['Calibri', 'Yu Gothic', [0.88, 0.88, 0.8]],
	['Calibri', 'Microsoft YaHei', [0.762, 0.859, 0.8]],
	['Calibri', 'Microsoft JhengHei', [0.89, 0.859, 0.8]],
	['Calibri', 'Malgun Gothic', [0.8, 0.859, 0.8]],
	['Calibri', 'No Such Font', [0.859, 0.859, 0.8]],
	['Times New Roman', undefined, [0.88, 0.88, 0.8]],
	['Georgia', 'SimSun', [0.859, 0.88, 0.8]],
	['Malgun Gothic', undefined, [0.8, 0.8, 0.8]],
	['Calibri', 'Arial', [0.859, 0.859, 0.8]],
	['Garamond', 'MS Gothic', [0.859, 0.859, 0.8]],
	['SimSun', 'Yu Gothic', [0.859, 0.859, 0.8]],
	['Yu Gothic', 'SimSun', [0.88, 0.88, 0.8]],
])(
	'takes Asian letters in %s with the Asian font %s from the fonts Visio does',
	(own, asian, shares) => {
		const run = measured('\u6f22', {
			fontFamily: own,
			...(asian ? { asianFontFamily: asian } : {}),
		});
		expect([run.hanAscent, run.kanaAscent, run.hangulAscent]).toEqual(shares);
		expect(measured('a', { fontFamily: own })).not.toHaveProperty('hanAscent');
	},
);

it('cuts a run where the font changes, and keeps its text', () => {
	const run = measured('a\u6f22\ufe00\u3042\u3002\ud55c b', { position: 'superscript' });
	const pieces = fontPieces(run);
	expect(pieces.map((piece) => piece.text)).toEqual([
		'a',
		'\u6f22\ufe00',
		'\u3042\u3002',
		'\ud55c',
		' b',
	]);
	expect(pieces.map((piece) => piece.ascent)).toEqual([0.75, 0.859, 0.859, 0.8, 0.75]);
	const arial = fontPieces(measured('a\u6f22', { fontFamily: 'Arial', position: 'subscript' }));
	expect(arial.map((piece) => [piece.positionSize, piece.positionShift])).toEqual([
		[0.65, -0.138],
		[0.667, -0.14],
	]);
	const plain = measured('plain');
	expect(fontPieces(plain)).toEqual([plain]);
});
