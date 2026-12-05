import { beforeAll, describe, expect, it } from 'vitest';
import { loadHintedAdvances } from './hinted-advances';
import type { FontView } from './types';
import { printWrapWidth, screenTextWidth, screenWrap } from './wrap-fit';

beforeAll(loadHintedAdvances);

const font = (family: string, sizePx: number): FontView => ({
	family,
	sizePx,
	bold: false,
	italic: false,
	strike: false,
	color: '#000000',
});

const unmeasured = (): number => {
	throw new Error('the measured advances should be used');
};

describe('screenTextWidth', () => {
	it('adds the whole-pixel advances Windows lays Calibri out with', () => {
		// GDI's text extents (GetTextExtentPoint32) at 15 and 22 px ems.
		const at15: [string, number][] = [
			['alpha zeta', 63],
			['beta theta', 64],
			['meadow orchard', 104],
			['omicron omicron', 105],
			['gamma omicron meadow', 156],
			['epsilon meadow meadow', 160],
		];
		for (const [text, width] of at15)
			expect([text, screenTextWidth(text, font('Calibri', 15), unmeasured)]).toEqual([text, width]);
		const at22: [string, number][] = [
			['alpha delta', 102],
			['meadow meadow', 165],
			['alpha alpha kappa', 168],
		];
		for (const [text, width] of at22)
			expect([text, screenTextWidth(text, font('Calibri', 22), unmeasured)]).toEqual([text, width]);
	});

	it('measures other families, faces and accented letters with their whole-pixel advances', () => {
		// GDI's text extents of the strings at these pixel ems.
		const measured: [string, string, number, boolean, boolean, number][] = [
			['be rho', 'Arial', 20, false, false, 56],
			['is eta', 'Times New Roman', 24, false, true, 52],
			['in in id', 'Aptos Narrow', 22, false, false, 56],
			['my on', 'Georgia', 20, true, false, 63],
			['fjord', 'Verdana', 16, true, true, 43],
			['café crème', 'Calibri', 15, false, false, 68],
			// The accented letters are measured as their base letters.
			['Ångstrom', 'Arial', 15, false, false, 63],
		];
		for (const [text, family, em, bold, italic, width] of measured)
			expect([
				text,
				screenTextWidth(text, { ...font(family, em), bold, italic }, unmeasured),
			]).toEqual([text, width]);
	});

	it('scales the measured width to the pixel em for other fonts', () => {
		const measure = (text: string) => text.length * 7;
		expect(screenTextWidth('abcd', font('Fixture', 14.5), measure)).toBeCloseTo((28 * 15) / 14.5);
	});
});

/**
 * Excel's screen thresholds, measured at 144 dpi through `Rows(n).AutoFit` with whole-pixel
 * advances (GDI) of every string: per column of `column` device pixels, the widest text kept on
 * one line and the narrowest wrapped, for the cell font's digit width and the Normal font's.
 */
const SCREEN: { digit: number; mdw: number; columns: [number, number, number][] }[] = [
	{
		// Calibri 11 (22 px em) in a Calibri 11 workbook.
		digit: 11,
		mdw: 11,
		columns: [
			[40, 31, 32],
			[96, 87, 88],
			[140, 131, 132],
			[141, 132, 133],
			[142, 132, 133],
			[186, 176, 177],
			[187, 176, 177],
			[236, 224, 225],
			[292, 279, 280],
			[352, 338, 339],
			[411, 396, 397],
			[418, 402, 403],
		],
	},
	{
		// Calibri 14 (28 px em).
		digit: 14,
		mdw: 11,
		columns: [
			[44, 33, 34],
			[140, 129, 130],
			[144, 132, 133],
			[236, 222, 223],
			[352, 336, 337],
			[416, 398, 399],
		],
	},
	{
		// Calibri 7.5 (15 px em, Calibri 11 at 96 dpi).
		digit: 7,
		mdw: 11,
		columns: [
			[44, 37, 38],
			[140, 132, 133],
			[236, 226, 227],
			[352, 340, 341],
			[416, 402, 403],
		],
	},
	{
		// Calibri 11 in a workbook whose Normal font is Calibri 8 (8 px digits).
		digit: 11,
		mdw: 8,
		columns: [
			[46, 37, 38],
			[142, 131, 132],
			[238, 224, 225],
			[352, 335, 336],
			[418, 399, 400],
		],
	},
	{
		// Calibri 11 in a workbook whose Normal font is Calibri 14 (14 px digits).
		digit: 11,
		mdw: 14,
		columns: [
			[46, 37, 38],
			[178, 168, 169],
			[292, 280, 281],
			[418, 404, 405],
		],
	},
];

describe('screenWrap', () => {
	it('keeps the margin Excel keeps, growing with the text', () => {
		for (const { digit, mdw, columns } of SCREEN) {
			// Text of n px: one pixel per letter, digits as wide as the font's.
			const measure = (text: string) => (/^\d$/u.test(text) ? digit : text.length);
			const rule = screenWrap(font('Fixture', 22), measure, mdw);
			const fits = (width: number, column: number) =>
				rule.extent('x'.repeat(width)) <= rule.room(column);
			for (const [column, lastFit, firstWrap] of columns)
				expect([digit, mdw, column, fits(lastFit, column), fits(firstWrap, column)]).toEqual([
					digit,
					mdw,
					column,
					true,
					false,
				]);
		}
	});
});

describe('printWrapWidth', () => {
	it('keeps the printer margin Excel keeps, by the digit width of the font', () => {
		// Excel's PDF export at 600 dpi: a line fits when it is at most the column less this many
		// printer pixels, for fonts whose digits are this many printer pixels wide.
		const margins: [number, number][] = [
			[25, 18],
			[34, 22],
			[42, 26],
			[46, 28],
			[47, 28],
			[51, 30],
			[67, 38],
		];
		const scale = 600 / 96;
		for (const [digit, margin] of margins) {
			const width = printWrapWidth(752 / scale, font('Fixture', 92 / scale), digit / scale);
			expect(width * scale).toBeCloseTo(752 - margin, 9);
		}
	});
});
