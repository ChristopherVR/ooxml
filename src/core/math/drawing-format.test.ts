import { describe, expect, it } from 'vitest';

import { drawingFormatOf, withDrawingFormat } from './drawing-format';
import { convertLatexToOmml } from './latex-to-omml';
import { getOmmlMathColor, getOmmlMathFontSize } from './omml-color';
import { ommlToXml } from './omml-to-xml';

const white = {
	'@_sz': '4000',
	'@_i': '1',
	'a:solidFill': { 'a:srgbClr': { '@_val': 'FFFFFF' } },
};
const run = (text: string, format?: object) => ({
	'm:t': text,
	...(format && { 'a:rPr': format }),
});

describe('the character format of an equation', () => {
	it('is the one that most of it has', () => {
		const red = { ...white, '@_sz': '1000' };
		expect(
			drawingFormatOf({
				'm:oMath': { 'm:r': [run('a', red), run('bcd', white), run('e')] },
			}),
		).toBe(white);
		expect(drawingFormatOf({ 'm:oMath': { 'm:r': run('a') } })).toBeUndefined();
	});

	it('goes to every run and to the sign of every structure', () => {
		const xml = ommlToXml(
			withDrawingFormat(convertLatexToOmml(String.raw`\frac{a}{b}+\sin{x}`), white),
		);
		expect(xml.match(/ sz="4000"/gu)).toHaveLength(7);
		expect(xml).toContain('<m:f><m:fPr><m:ctrlPr><a:rPr i="1" sz="4000">');
		// A name of a function is upright, and its format says so.
		expect(xml).toMatch(/<m:sty m:val="p"\/><\/m:rPr><a:rPr b="0" i="0" sz="4000">/u);
		expect(xml).not.toContain('<m:num><m:ctrlPr>');
	});

	it('is what it is drawn in, and does not replace one of its own', () => {
		const math = withDrawingFormat({ 'm:oMath': { 'm:r': run('a', white) } }, { '@_sz': '100' });
		expect(getOmmlMathColor(math)).toBe('#FFFFFF');
		expect(getOmmlMathFontSize(math)).toBe(40);
	});
});
