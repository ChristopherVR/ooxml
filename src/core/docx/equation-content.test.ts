import { describe, expect, it } from 'vitest';
import { onlyFormula } from './equation-content';

const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const math = (content: string, attributes = '') =>
	`<m:oMath xmlns:m="${M}" xmlns:w="${W}" xmlns:r="${R}"${attributes}>${content}</m:oMath>`;

describe('onlyFormula', () => {
	it('accepts a formula with its text formatting', () => {
		const run =
			'<m:r><m:rPr><m:sty m:val="p"/></m:rPr><w:rPr><w:rFonts w:ascii="Cambria Math"/><w:i/></w:rPr><m:t>x</m:t></m:r>';
		const fraction = `<m:f><m:fPr><m:ctrlPr><w:rPr><w:b/></w:rPr></m:ctrlPr></m:fPr><m:num>${run}</m:num><m:den><m:r><w:br/></m:r></m:den></m:f>`;
		expect(onlyFormula(math(run + fraction))).toBe(true);
	});

	it.each([
		['a field instruction', '<m:r><w:instrText>INCLUDETEXT x</w:instrText></m:r>'],
		['a field marker', '<m:r><w:fldChar w:fldCharType="begin"/></m:r>'],
		['a simple field', '<w:fldSimple w:instr="DDE x"><m:r><m:t>1</m:t></m:r></w:fldSimple>'],
		['a link', '<w:hyperlink w:anchor="a"><m:r><m:t>1</m:t></m:r></w:hyperlink>'],
		['an object', '<m:r><w:object/></m:r>'],
		['a picture', '<m:r><w:drawing/></m:r>'],
		['a note', '<m:r><w:footnoteReference w:id="2"/></m:r>'],
		['a field hidden in formatting', '<m:r><w:rPr><w:instrText>DDE</w:instrText></w:rPr></m:r>'],
		['markup of another kind', '<x:shape xmlns:x="urn:x"/>'],
		['a relationship', '<m:r r:id="rId1"><m:t>1</m:t></m:r>'],
	])('refuses %s', (_what, content) => expect(onlyFormula(math(content))).toBe(false));

	it('refuses markup that cannot be read', () => {
		expect(onlyFormula('<m:oMath>')).toBe(false);
		expect(onlyFormula('')).toBe(false);
	});
});
