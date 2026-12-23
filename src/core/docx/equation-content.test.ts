import { describe, expect, it } from 'vitest';
import { includedFormula, onlyFormula, pastedEquation } from './equation-content';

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

	it.each([
		[
			'changed formatting',
			'<m:r><w:rPr><w:b/><w:rPrChange w:id="1"><w:rPr/></w:rPrChange></w:rPr></m:r>',
		],
		['an insertion', '<w:ins w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"><m:r/></w:ins>'],
		['a deletion', '<w:del w:id="1" w:author="A"><m:r><w:delText>x</w:delText></m:r></w:del>'],
		[
			'an insertion of a mark',
			'<m:f><m:fPr><m:ctrlPr><w:rPr><w:ins w:id="1"/></w:rPr></m:ctrlPr></m:fPr></m:f>',
		],
		['a bookmark', '<w:bookmarkStart w:id="1" w:name="x"/><m:r/><w:bookmarkEnd w:id="1"/>'],
	])('accepts %s only as an annotation of this document', (_what, content) => {
		expect(onlyFormula(math(content))).toBe(false);
		expect(onlyFormula(math(content), { annotations: true })).toBe(true);
	});

	it.each([
		[
			'a field in an insertion',
			'<w:ins w:id="1"><m:r><w:instrText>DDE</w:instrText></m:r></w:ins>',
		],
		['a deleted field', '<w:del w:id="1"><m:r><w:delInstrText>DDE</w:delInstrText></m:r></w:del>'],
		['a picture in an insertion', '<w:ins w:id="1"><m:r><w:drawing/></m:r></w:ins>'],
		[
			'a link in old formatting',
			'<m:r><w:rPr><w:rPrChange w:id="1"><w:hyperlink/></w:rPrChange></w:rPr></m:r>',
		],
		['a comment', '<m:r><w:commentReference w:id="1"/></m:r>'],
		['a relationship on a change', '<w:ins w:id="1" r:id="rId1"><m:r/></w:ins>'],
	])('refuses %s with annotations too', (_what, content) =>
		expect(onlyFormula(math(content), { annotations: true })).toBe(false),
	);

	it('accepts the text effects of Word 2010, and nothing else in their place', () => {
		const effect = (inner: string) =>
			math(
				`<m:r><w:rPr xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">${inner}</w:rPr></m:r>`,
			);
		const glow = '<w14:glow w14:rad="1"><w14:srgbClr w14:val="FF0000"/></w14:glow>';
		expect(onlyFormula(effect(glow))).toBe(true);
		expect(onlyFormula(effect('<w14:glow><w:instrText/></w14:glow>'))).toBe(false);
		expect(onlyFormula(effect('<w14:contentPart/>'))).toBe(false);
	});

	it('refuses markup whose root is no equation', () => {
		expect(onlyFormula(`<w:t xmlns:w="${W}">x</w:t>`)).toBe(false);
	});

	it.each([
		['a commented range', '<w:commentRangeStart w:id="1"/><m:r/><w:commentRangeEnd w:id="1"/>'],
		['an editable range', '<w:permStart w:id="1" w:ed="A"/><m:r/><w:permEnd w:id="1"/>'],
		[
			'a deleted control character',
			'<m:f><m:fPr><m:ctrlPr><w:del w:id="1"><w:rPr><w:b/></w:rPr></w:del></m:ctrlPr></m:fPr></m:f>',
		],
		['an inserted run mark', '<m:r><w:ins w:id="1"><w:rPr/></w:ins><m:t>x</m:t></m:r>'],
	])('accepts %s only with annotations', (_what, content) => {
		expect(onlyFormula(math(content))).toBe(false);
		expect(onlyFormula(math(content), { annotations: true })).toBe(true);
	});

	it.each([
		['text outside a run', '<w:t>x</w:t>'],
		['an element in a property', '<m:r><w:rPr><w:b><w:i/></w:b></w:rPr></m:r>'],
		['an element in text', '<m:r><m:t><m:r/></m:t></m:r>'],
		['text among properties', '<m:r><w:rPr><w:t>x</w:t></w:rPr></m:r>'],
		['a processing instruction', '<m:r><?mso x?><m:t>x</m:t></m:r>'],
		[
			'compatibility markup',
			'<m:r xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w"/>',
		],
	])('refuses %s in both modes', (_what, content) => {
		expect(onlyFormula(math(content))).toBe(false);
		expect(onlyFormula(math(content), { annotations: true })).toBe(false);
	});

	it('refuses a prefix it does not declare, which another document would', () => {
		const bare = (attribute: string) =>
			`<m:oMath xmlns:m="${M}"><m:r ${attribute}><m:t xml:space="preserve"> x</m:t></m:r></m:oMath>`;
		expect(onlyFormula(bare(''))).toBe(true);
		for (const attribute of ['r:id="rId1"', 'q:id="rId1"']) {
			expect(onlyFormula(bare(attribute))).toBe(false);
			expect(onlyFormula(bare(attribute), { annotations: true })).toBe(false);
		}
	});

	it('refuses markup that cannot be read', () => {
		expect(onlyFormula('<m:oMath>')).toBe(false);
		expect(onlyFormula('')).toBe(false);
	});
});

describe('includedFormula', () => {
	const run = '<m:r><m:t>x</m:t></m:r>';

	it('gives a formula as it is, and one with a bookmark without it', () => {
		expect(includedFormula(math(run))).toBe(math(run));
		const marked = includedFormula(
			math(`<w:bookmarkStart w:id="1" w:name="x"/>${run}<w:bookmarkEnd w:id="1"/>`),
		)!;
		expect(marked).toContain(run);
		expect(marked).not.toContain('bookmark');
	});

	it.each([
		['a tracked change', `<w:ins w:id="1">${run}</w:ins>`],
		['an object beside a bookmark', '<w:bookmarkStart><w:object/></w:bookmarkStart><w:object/>'],
	])('gives nothing for %s', (_what, content) =>
		expect(includedFormula(math(content))).toBeUndefined(),
	);

	it('gives nothing for markup that cannot be read', () => {
		expect(includedFormula('<m:oMath>')).toBeUndefined();
	});
});

describe('pastedEquation', () => {
	const run = '<m:r><m:t>x</m:t></m:r>';

	it('gives an inline and a display equation, without bookmarks', () => {
		expect(pastedEquation(math(run))).toEqual({ omml: math(run), display: false });
		const display = `<m:oMathPara xmlns:m="${M}">${math(run)}</m:oMathPara>`;
		expect(pastedEquation(display)).toEqual({ omml: display, display: true });
		const marked = pastedEquation(math(`<w:bookmarkStart w:id="1" w:name="x"/>${run}`))!;
		expect(marked.omml).toContain(run);
		expect(marked.omml).not.toContain('bookmark');
	});

	it.each([
		['a part of an equation', `<m:r xmlns:m="${M}"><m:t>x</m:t></m:r>`],
		['a field instruction', math('<m:r><w:instrText>DDE x</w:instrText></m:r>')],
		['broken markup', '<m:oMath>'],
		['no markup', ''],
		['more than any formula has', math(`<m:r><m:t>${'x'.repeat(1024 * 1024)}</m:t></m:r>`)],
	])('gives nothing for %s', (_what, omml) => expect(pastedEquation(omml)).toBeUndefined());
});
