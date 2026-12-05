// Excel's wrap thresholds for other families, faces and indents, measured through its COM object
// model (`Rows(n).AutoFit` at 144 dpi, so a pixel em is twice the point size) and its PDF export
// (#752). Each row holds the widest string Excel kept on one line and the narrowest it wrapped.
import { beforeAll, describe, expect, it } from 'vitest';
import { loadHintedAdvances } from './hinted-advances';
import type { FontView } from './types';
import { indentUnit, printWrap, screenWrap } from './wrap-fit';

beforeAll(loadHintedAdvances);

type Face = 'regular' | 'bold' | 'italic' | 'bolditalic';

const font = (family: string, sizePx: number, face: Face = 'regular'): FontView => ({
	family,
	sizePx,
	bold: face.startsWith('bold'),
	italic: face.endsWith('italic'),
	strike: false,
	color: '#000000',
});

const unmeasured = (): number => {
	throw new Error('the measured advances should be used');
};

/** Family, pixel em, face, column (px), indent levels, last string kept, first string wrapped. */
const SCREEN: [string, number, Face, number, number, string, string][] = [
	['Arial', 20, 'regular', 64, 0, 'up eta', 'be rho'],
	[
		'Arial',
		20,
		'regular',
		300,
		0,
		'tau amber orchard lucky omicron',
		'field meadow amber id river east',
	],
	['Times New Roman', 22, 'regular', 64, 0, 'ill fit l', 'is east'],
	[
		'Times New Roman',
		22,
		'regular',
		300,
		0,
		'mu ember mill birch vivid kappa',
		'mum mom www mw mmm mmm',
	],
	[
		'Cambria',
		24,
		'regular',
		300,
		0,
		'tilt lilt jilt fit flit fill lilt fit jilt',
		'by cedar birch pi cedar kiwi',
	],
	['Aptos Narrow', 22, 'regular', 64, 0, 'eta an', 'in in id'],
	[
		'Aptos Narrow',
		22,
		'regular',
		300,
		0,
		'pi frost gamma willow my epsilon',
		'in up omicron eta granite lambda',
	],
	['Aptos', 22, 'bold', 300, 0, 'yak gamma at ivory amber ax', 'mm mow mm mow www wm'],
	[
		'Verdana',
		18,
		'regular',
		300,
		0,
		'on orchard jumbo cloud it cedar',
		'amber maple upsilon on granite',
	],
	['Verdana', 20, 'bold', 64, 0, 'il tilt', 'is up'],
	['Georgia', 20, 'regular', 300, 0, 'mum www mom wow wmw mw', 'mm mow wmw mmm mm www'],
	[
		'Segoe UI',
		18,
		'regular',
		300,
		0,
		'gamma delta omicron mu field west',
		'on amber coral granite orchard frost',
	],
	['Tahoma', 16, 'regular', 64, 0, 'zeta me', 'fill coral'],
	[
		'Calibri Light',
		28,
		'regular',
		300,
		0,
		'as yak me cloud on south',
		'delta ivory us id mill lucky',
	],
	// Italic text is measured `floor(ascent / 5)` px wider.
	['Calibri', 22, 'italic', 64, 0, 'psi ox', 'an chi'],
	[
		'Calibri',
		22,
		'italic',
		300,
		0,
		'kappa maple nu south psi sigma',
		'beta gamma ember epsilon kiwi',
	],
	[
		'Arial',
		20,
		'bolditalic',
		300,
		0,
		'quill kiwi or harbour lucky chi',
		'or west harbour cedar upsilon',
	],
	['Times New Roman', 24, 'italic', 64, 0, 'it fox', 'is eta'],
	[
		'Georgia',
		18,
		'bolditalic',
		300,
		0,
		'tau granite willow no delta to',
		'kappa phi east cloud stone we',
	],
	['Aptos Narrow', 22, 'bolditalic', 64, 0, 'lilt fill', 'chi jig'],
	// Indented text loses three of the Normal font's (Calibri 11) spaces a level, 15 px.
	['Calibri', 22, 'regular', 100, 1, 'at sigma', 'cedar ax'],
	[
		'Calibri',
		22,
		'regular',
		300,
		1,
		'orchard beta orchard orchard',
		'omega east wax field omicron',
	],
	['Calibri', 22, 'regular', 200, 2, 'beta lambda xi as', 'kiwi rho so maple'],
	['Calibri', 22, 'regular', 300, 3, 'upsilon epsilon mill jig wall', 'maple nu omicron eta zeta'],
	['Calibri', 22, 'regular', 300, 5, 'a zeta id lambda jumbo', 'coral he xi amber chi us'],
];

describe('screenWrap on measured faces', () => {
	it("keeps Excel's thresholds for other families, italic faces and indents", () => {
		const unit = indentUnit(font('Calibri', 22), unmeasured, 'screen');
		expect(unit).toBe(15);
		for (const [family, em, face, column, indent, kept, wrapped] of SCREEN) {
			const rule = screenWrap(font(family, em, face), unmeasured, 11);
			const room = rule.room(column - indent * unit);
			expect([family, face, column, indent, rule.extent(kept) <= room]).toEqual([
				family,
				face,
				column,
				indent,
				true,
			]);
			expect([family, face, column, indent, rule.extent(wrapped) <= room]).toEqual([
				family,
				face,
				column,
				indent,
				false,
			]);
		}
	});

	it("indents by three of the Normal font's spaces a level", () => {
		// A workbook whose Normal font is Arial 10 (20 px em): 18 px a level.
		const unit = indentUnit(font('Arial', 20), unmeasured, 'screen');
		expect(unit).toBe(18);
		const rule = screenWrap(font('Calibri', 22), unmeasured, 11);
		const room = rule.room(300 - 2 * unit);
		expect(rule.extent('kappa amber maple granite')).toBeLessThanOrEqual(room);
		expect(rule.extent('upsilon cedar no lambda go')).toBeGreaterThan(room);
	});
});

/** Family, points, face, column (Calibri 11 digits), indent levels, last kept, first wrapped. */
const PRINTED: [string, number, Face, number, number, string, string][] = [
	['Arial', 10, 'regular', 16, 0, 'be east harbour rho', 'west jig alpha to my'],
	['Times New Roman', 11, 'regular', 16, 0, 'a tau lambda mu do', 'meadow vivid ax in'],
	['Cambria', 12, 'regular', 16, 0, 'rho gamma delta', 'south id fjord chi'],
	['Aptos Narrow', 11, 'regular', 16, 0, 'ox me harbour coral', 'frost on nu wall zeta'],
	['Verdana', 9, 'regular', 16, 0, 'at amber to zeta pi', 'ember alpha yak id'],
	['Georgia', 10, 'bold', 16, 0, 'of id my harbour', 'jig harbour theta'],
	['Segoe UI', 9, 'regular', 16, 0, 'stone granite wax iota', 'to do stone my me he'],
	['Calibri', 11, 'italic', 16, 0, 'jumbo at willow ox', 'up if chi to birch he'],
	['Arial', 10, 'bolditalic', 16, 0, 'go jig no north on', 'xi eta me iota zeta'],
	['Times New Roman', 12, 'italic', 16, 0, 'xi in my he maple', 'mill omicron kiwi'],
	['Calibri', 11, 'regular', 16, 1, 'us so to jumbo us', 'willow delta ivory'],
	['Calibri', 11, 'regular', 16, 3, 'as field willow', 'he granite mill'],
	['Arial', 14, 'regular', 16, 2, 'ok slate chi', 'delta it a jig'],
];

describe('printWrap', () => {
	it("breaks lines where Excel's printer does, with the advances at the printer's em", () => {
		// The Normal font is Calibri 11: 47 printer pixels a digit, 63 a level of indent.
		const unit = indentUnit(font('Calibri', (11 * 4) / 3), unmeasured, 'print');
		expect(unit).toBe(63);
		for (const [family, points, face, width, indent, kept, wrapped] of PRINTED) {
			const wrap = printWrap(
				(width * 47) / 6.25,
				font(family, (points * 4) / 3, face),
				unmeasured,
				indent * unit,
			);
			const fits = (text: string) => wrap.measure(text) <= wrap.width;
			expect([family, face, indent, fits(kept), fits(wrapped)]).toEqual([
				family,
				face,
				indent,
				true,
				false,
			]);
		}
	});

	it('scales the widths of characters the table does not have', () => {
		const measure = (text: string) => text.length * 10;
		const wrap = printWrap(100, font('Fixture', 16), measure);
		// 16 CSS px is a 100 px printer em: the 10 px advances are 62.5 printer pixels, 10 CSS px.
		expect(wrap.measure('ab')).toBeCloseTo(20, 9);
	});
});
