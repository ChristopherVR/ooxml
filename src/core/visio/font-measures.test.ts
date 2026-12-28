import { expect, it } from 'vitest';
import { setFontMeasures } from './font-measures';
import type { VisioTextRun } from './model';
import {
	eastAsian,
	fontShares,
	hasLetterLine,
	laidOutPieces,
	letterLinePieces,
} from './run-measures';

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
	setFontMeasures([run], eastAsian, hasLetterLine);
	return run;
};

it('takes the numbers of the face, or of the family where they are the same', () => {
	const share = (extra: Partial<VisioTextRun>) => measured('a', extra).ascent;
	expect(share({ fontFamily: ' ARIAL ' })).toBe(0.776);
	expect(share({ fontFamily: 'Arial', bold: true })).toBe(0.776);
	expect(share({ fontFamily: 'Arial', italic: true })).toBe(0.778);
	expect(share({ fontFamily: 'Times New Roman', bold: true, italic: true })).toBe(0.758);
	expect(share({ fontFamily: 'Rockwell' })).toBe(0.757);
	expect(share({ fontFamily: 'Bookman Old Style', bold: true })).toBe(0.763);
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

it('counts each font a text of the run is drawn in once', () => {
	const run = measured('a\u6f22', { asianFontFamily: 'Microsoft YaHei' });
	const shares = (text?: string) => Array.from(fontShares(run, text));
	expect(shares()).toEqual([0.75]);
	expect(shares('a b')).toEqual([0.75]);
	expect(shares('\u6f22\ufe00\u6f22')).toEqual([0.762]);
	expect(shares('\u6f22\u3042\ud55c\u6f22 ')).toEqual([0.762, 0.859, 0.8, 0.75]);
});

it('cuts a raised run where Asian letters begin and end, and keeps its text', () => {
	const cut = (text: string, extra: Partial<VisioTextRun>) =>
		laidOutPieces(measured(text, { fontFamily: 'Arial', ...extra }));
	const pieces = cut('a\u6f22\ufe00\u3042\u3002\ud55c b', { position: 'superscript' });
	expect(pieces.map((piece) => [piece.text, piece.positionSize, piece.positionShift])).toEqual([
		['a', 0.65, 0.477],
		['\u6f22\ufe00\u3042\u3002\ud55c', 0.667, 0.3],
		[' b', 0.65, 0.477],
	]);
	const lowered = cut('a\u6f22', { position: 'subscript' });
	expect(lowered.map((piece) => piece.positionShift)).toEqual([-0.138, -0.14]);
	expect(cut('a\u6f22', {})).toHaveLength(1);
	expect(cut('plain', { position: 'subscript' })).toHaveLength(1);
});

it('leaves small and all capitals to each piece', () => {
	const cut = (textCase: 'small-caps' | 'all-caps') =>
		laidOutPieces(measured('a\u6f22b \u00dfc \u6f22 b', { position: 'superscript', textCase }));
	// Small and all capitals do not depend on the letters around them.
	for (const other of ['small-caps', 'all-caps'] as const)
		expect(cut(other).map(({ text, textCase }) => [text, textCase])).toEqual([
			['a', other],
			['\u6f22', other],
			['b \u00dfc ', other],
			['\u6f22', other],
			[' b', other],
		]);
});

it('knows where the lines at the letters of a font are, for runs that have one', () => {
	expect(measured('a')).not.toHaveProperty('letterLines');
	const pieces = (text: string, extra: Partial<VisioTextRun>) =>
		letterLinePieces(measured(text, extra)).map((piece) => [
			piece.text,
			...piece.lines.slice(0, 2),
		]);
	const calibri = [0.113, 0.065];
	expect(pieces('ab', { underline: true })).toEqual([['ab', ...calibri]]);
	expect(pieces('ab', { overline: true, fontFamily: 'No Such Font' })).toEqual([
		['ab', ...calibri],
	]);
	expect(pieces('ab', { doubleStrikethrough: true, fontFamily: 'Arial', bold: true })).toEqual([
		['ab', 0.106, 0.105],
	]);
	// Each Asian letter goes by the font it is drawn in, a variation selector by that of its letter.
	expect(pieces('a\u6f22\ufe00\u3042\ud55c b', { underline: true })).toEqual([
		['a', ...calibri],
		['\u6f22\ufe00\u3042', expect.any(Number), expect.any(Number)],
		['\ud55c', expect.any(Number), expect.any(Number)],
		[' b', ...calibri],
	]);
	const unknown = measured('\u6f22', { fontFamily: 'No Such Font', underline: true });
	expect(unknown).not.toHaveProperty('letterLines');
	expect(letterLinePieces(unknown)).toHaveLength(1);
});
