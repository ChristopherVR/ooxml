import { describe, expect, it } from 'vitest';
import { onlyFormatting, onlyPhoneticGuide } from './raw-formatting';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';

describe('onlyFormatting', () => {
	it.each([
		['run properties', `<w:rPr ${W} ${W14}><w:b/><w14:glow w14:rad="5"/></w:rPr>`],
		[
			'paragraph properties',
			`<w:pPr ${W}><w:pBdr><w:top w:val="single"/></w:pBdr><w:tabs><w:tab w:val="left" w:pos="1"/></w:tabs></w:pPr>`,
		],
		['table properties', `<w:tblPr ${W}><w:tblW w:w="0" w:type="auto"/></w:tblPr>`],
		[
			'form field data',
			`<w:ffData ${W}><w:name w:val="a"/><w:checkBox><w:sizeAuto/></w:checkBox></w:ffData>`,
		],
		['a fill', `<a:solidFill ${A}><a:srgbClr val="FF0000"/></a:solidFill>`],
		[
			'a layout of SmartArt',
			`<dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" ${R}><dgm:shape r:blip=""/></dgm:layoutDef>`,
		],
		['several elements of a chart', '<c:x/><a:ln w="1"/>'],
		[
			'a choice of one',
			`<mc:AlternateContent ${MC}><mc:Choice Requires="c14"><c:x/></mc:Choice></mc:AlternateContent>`,
		],
		['a part with an XML declaration', `<?xml version="1.0" encoding="UTF-8"?><c:style ${C}/>`],
	])('accepts %s', (_name, xml) => expect(onlyFormatting(xml)).toBe(true));

	it.each([
		['a run', `<w:rPr ${W}><w:r><w:t>a</w:t></w:r></w:rPr>`],
		['a field', `<w:pPr ${W}><w:fldSimple w:instr="DATE"/></w:pPr>`],
		['a macro of a form field', `<w:ffData ${W}><w:entryMacro w:val="a"/></w:ffData>`],
		['a relationship', `<a:blip ${A} ${R} r:link="rId1"/>`],
		['a picture', `<a:blip ${A} ${R} r:embed="rId1"/>`],
		['a relationship of a run', `<w:rPr ${W} ${R} r:id="rId1"/>`],
		['a relationship whose prefix is not declared', `<a:blip ${A} r:embed="rId1"/>`],
		['a link of a drawing', `<a:hlinkClick ${A} action="a"/>`],
		['a header', `<w:pPr ${W} ${R}><w:sectPr><w:headerReference r:id="rId1"/></w:sectPr></w:pPr>`],
		['a compatibility directive', `<w:rPr ${W} ${MC} mc:Ignorable="w"/>`],
		['a field in a choice', `<mc:Fallback ${MC}><w:fldSimple w:instr="DATE"/></mc:Fallback>`],
		['another namespace', '<b xmlns="http://www.w3.org/1999/xhtml"/>'],
		['a processing instruction', `<w:rPr ${W}><?a b?></w:rPr>`],
		['no XML', '<'],
		['very long markup', `<w:rPr ${W}/>${' '.repeat(2 ** 20)}`],
	])('refuses %s', (_name, xml) => expect(onlyFormatting(xml)).toBe(false));
});

it('takes a picture whose id is known, on the elements that show one', () => {
	const known = (id: string) => id === 'rId1';
	const sound = `<a:wavAudioFile ${A} ${R} r:embed="rId1"/>`;
	for (const id of ['rId1', 'rId2'])
		expect(onlyFormatting(`<a:blip ${A} ${R} r:embed="${id}"/>`, known)).toBe(known(id));
	expect(onlyFormatting(sound, known)).toBe(false);
});

it('takes a phonetic guide for its text and properties only', () => {
	const guide = (inner: string) =>
		`<w:ruby ${W}><w:rubyPr><w:lid w:val="ja-JP"/></w:rubyPr><w:rt><w:r><w:t>a</w:t></w:r></w:rt><w:rubyBase>${inner}</w:rubyBase></w:ruby>`;
	expect(onlyPhoneticGuide(guide('<w:r><w:t>b</w:t></w:r>'))).toBe(true);
	expect(onlyPhoneticGuide(guide('<w:r><w:instrText>DATE</w:instrText></w:r>'))).toBe(false);
	expect(onlyFormatting(guide('<w:r><w:t>b</w:t></w:r>'))).toBe(false);
});
