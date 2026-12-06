import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { DocumentModel, Paragraph } from './model';
import { resolveParagraphFormatting } from './paragraph-styles';
import { loadDocx } from './parse';
import { resolveRunFormatting } from './run-formatting';
import { para, wordPackage } from './test-support/styles-numbering-fixture';

// Styles and runs measured in Word 16 (16.0.20625) through Range.Font, Range.ParagraphFormat,
// Range.CharacterStyle and Range.ParagraphStyle, and its PDF output.
const EFFECTS = '<w:b/><w:outline/><w:shadow/><w:emboss/><w:smallCaps/><w:dstrike/>';
const STYLES =
	'<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
	'<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/></w:style>' +
	`<w:style w:type="paragraph" w:styleId="PAll"><w:name w:val="P All"/><w:basedOn w:val="Normal"/><w:rPr>${EFFECTS}</w:rPr></w:style>` +
	`<w:style w:type="character" w:styleId="CAll"><w:name w:val="C All"/><w:rPr>${EFFECTS}</w:rPr></w:style>` +
	`<w:style w:type="character" w:styleId="CAllChild"><w:name w:val="C All Child"/><w:basedOn w:val="CAll"/><w:rPr>${EFFECTS}</w:rPr></w:style>` +
	'<w:style w:type="character" w:styleId="COff"><w:name w:val="C Off"/><w:rPr><w:b w:val="0"/><w:outline w:val="0"/></w:rPr></w:style>' +
	'<w:style w:type="character" w:styleId="CImprint"><w:name w:val="C Imprint"/><w:rPr><w:imprint/></w:rPr></w:style>' +
	'<w:style w:type="paragraph" w:styleId="PBold"><w:name w:val="P Bold"/><w:basedOn w:val="Normal"/><w:link w:val="PBoldChar"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr></w:style>' +
	'<w:style w:type="character" w:styleId="PBoldChar"><w:name w:val="P Bold Char"/><w:link w:val="PBold"/><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr></w:style>';

const run = (model: DocumentModel, index: number) => {
	const paragraph = model.blocks[index] as Paragraph;
	return resolveRunFormatting(paragraph.runs[0]!, {
		paragraphStyleId: paragraph.style,
		paragraphCatalog: model.paragraphStyles,
		runCatalog: model.characterStyles,
	});
};

const effects = (formatting: ReturnType<typeof run>) => ({
	bold: Boolean(formatting.bold),
	outline: Boolean(formatting.outline),
	shadow: Boolean(formatting.shadow),
	emboss: Boolean(formatting.emboss),
	smallCaps: Boolean(formatting.smallCaps),
	doubleStrike: Boolean(formatting.doubleStrike),
});
const on = {
	bold: true,
	outline: true,
	shadow: true,
	emboss: true,
	smallCaps: true,
	doubleStrike: true,
};
const off = {
	bold: false,
	outline: false,
	shadow: false,
	emboss: false,
	smallCaps: false,
	doubleStrike: false,
};

describe('the style cascade as Word 16 applies it', async () => {
	const bytes = await wordPackage({
		styles: STYLES,
		body: [
			para('PAll + CAll', '<w:pStyle w:val="PAll"/>', '<w:rStyle w:val="CAll"/>'),
			para('PAll + CAllChild', '<w:pStyle w:val="PAll"/>', '<w:rStyle w:val="CAllChild"/>'),
			para('CAllChild', '', '<w:rStyle w:val="CAllChild"/>'),
			para('PAll + COff', '<w:pStyle w:val="PAll"/>', '<w:rStyle w:val="COff"/>'),
			para(
				'PAll + CAll + direct off',
				'<w:pStyle w:val="PAll"/>',
				'<w:rStyle w:val="CAll"/><w:b w:val="0"/><w:outline/>',
			),
			para('rStyle names a paragraph style', '', '<w:rStyle w:val="PBold"/>'),
			para('pStyle names a character style', '<w:pStyle w:val="PBoldChar"/>'),
			para('CImprint', '', '<w:rStyle w:val="CImprint"/>'),
		].join(''),
	});
	const { model, save } = await loadDocx(bytes);

	it('toggles outline, shadow, emboss, small caps and double strike across style types', () => {
		expect(effects(run(model, 0))).toEqual(off);
		// The nearest style of one chain wins; it does not toggle its base.
		expect(effects(run(model, 1))).toEqual(off);
		expect(effects(run(model, 2))).toEqual(on);
		// An explicit off in a character style does not toggle the paragraph style's value.
		expect(effects(run(model, 3))).toEqual(on);
		// Direct formatting sets the value outright.
		expect(effects(run(model, 4))).toEqual({ ...off, outline: true });
		expect(run(model, 7).imprint).toBe(true);
	});

	it('ignores an rStyle naming a paragraph style and a pStyle naming a character style', () => {
		const linked = run(model, 5);
		expect(linked.bold).toBeFalsy();
		expect(linked.color).toBeUndefined();
		const paragraph = model.blocks[6] as Paragraph;
		expect(
			resolveParagraphFormatting(paragraph, model.paragraphStyles).justification,
		).toBeUndefined();
		expect(run(model, 6).bold).toBeFalsy();
	});

	it('writes the effect toggles of a new run and reads them back', async () => {
		const paragraph = model.blocks[2] as Paragraph;
		paragraph.runs.push({
			text: ' new',
			outline: true,
			shadow: false,
			emboss: true,
			imprint: true,
		});
		const saved = await save(model);
		const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string');
		expect(xml).toMatch(/<w:outline\/>/);
		expect(xml).toMatch(/<w:shadow w:val="0"\/>/);
		const reloaded = (await loadDocx(saved)).model.blocks[2] as Paragraph;
		expect(reloaded.runs.at(-1)).toMatchObject({
			outline: true,
			shadow: false,
			emboss: true,
			imprint: true,
		});
	});
});
