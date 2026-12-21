import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx, saveDocx, type TextRun } from './index';
import {
	createRubyGuide,
	restyleRubyGuide,
	RUBY_MAX_TEXT,
	rubyBaseRuns,
	rubyDefaults,
} from './ruby-edit';
import { editRubyText, parseRuby, writeRuby } from './ruby';
import { expectParagraph } from './test-support/access';
import { elements, parseXml } from './xml';

const guide = () =>
	createRubyGuide('東京', 'とうきょう', { baseSizePt: 12 }, { bold: true, fontSize: 12 });

async function roundTrip(run: TextRun) {
	const model = createDocument();
	model.blocks = [{ type: 'paragraph', id: 'p', runs: [{ text: 'a' }, run, { text: 'b' }] }];
	const bytes = await saveDocx(model);
	return expectParagraph((await loadDocx(bytes)).model.blocks[0]).runs.find((r) => r.ruby)!;
}

describe('creating a phonetic guide', () => {
	it('writes every guide property in schema order and keeps the base formatting', async () => {
		const created = guide();
		expect(created).toMatchObject({
			base: '東京',
			annotation: 'とうきょう',
			alignment: 'center',
			sizePt: 6,
			raisePt: 11,
			baseSizePt: 12,
			language: 'en-US',
		});
		const xml = parseXml(created.sourceXml).documentElement;
		const pr = elements(xml.getElementsByTagName('w:rubyPr')[0]!).map((c) => c.localName);
		expect(pr).toEqual(['rubyAlign', 'hps', 'hpsRaise', 'hpsBaseText', 'lid']);
		expect(elements(xml).map((c) => c.localName)).toEqual(['rubyPr', 'rt', 'rubyBase']);
		expect(rubyBaseRuns(created)).toMatchObject([{ text: '東京', bold: true, fontSize: 12 }]);
		const saved = await roundTrip({ text: '', ruby: created });
		expect(saved.ruby).toMatchObject({ base: '東京', annotation: 'とうきょう' });
		expect(saved.ruby!.sourceXml).toContain('w:rubyBase');
	});

	it('sets alignment, size, offset and the font of the reading', () => {
		const made = createRubyGuide('漢', 'かん', {
			baseSizePt: 11,
			alignment: 'distributeSpace',
			sizePt: 5.5,
			raisePt: 9,
			fontFamily: 'MS Mincho',
		});
		expect(made).toMatchObject({
			alignment: 'distributeSpace',
			sizePt: 5.5,
			raisePt: 9,
			fontFamily: 'MS Mincho',
		});
	});

	it('refuses text and numbers the file format cannot hold', () => {
		for (const [base, reading] of [
			['', 'a'],
			['a', ''],
			['a\nb', 'x'],
			['a', 'x'.repeat(101)],
		] as const)
			expect(() => createRubyGuide(base, reading, { baseSizePt: 12 })).toThrow(/one line/);
		for (const sizePt of [0, -1, 1639, Number.NaN])
			expect(() => createRubyGuide('a', 'b', { baseSizePt: 12, sizePt })).toThrow(/points/);
		expect(() => createRubyGuide('a', 'b', { baseSizePt: 12, fontFamily: 'a"b' })).toThrow();
		expect(() => createRubyGuide('a', 'b', { baseSizePt: 12, alignment: 'x' as 'left' })).toThrow();
	});
});

describe('restyling a phonetic guide', () => {
	it('counts characters, not code units, and falls back from a language it cannot state', () => {
		const text = '😀'.repeat(RUBY_MAX_TEXT);
		const guide = createRubyGuide(text, text, { baseSizePt: 12 }, { language: 'x-none' });
		expect(guide).toMatchObject({ base: text, annotation: text });
		expect(guide.sourceXml).toContain('<w:lid w:val="en-US"/>');
		expect(() => createRubyGuide(`${text}a`, 'a', { baseSizePt: 12 })).toThrow('100 characters');
		expect(
			createRubyGuide(
				'a',
				'b',
				{ baseSizePt: 12 },
				{ eastAsiaLanguage: 'x-none', language: 'ja-JP' },
			).sourceXml,
		).toContain('<w:lid w:val="ja-JP"/>');
		expect(() => createRubyGuide('a', 'b', { baseSizePt: 12, language: 'x-none' })).toThrow(
			'language',
		);
	});

	it('changes the properties and keeps text, run formatting and other properties', () => {
		const edited = editRubyText(guide(), { annotation: 'とうけい' });
		const restyled = restyleRubyGuide(edited, {
			alignment: 'left',
			raisePt: 3,
			fontFamily: 'Arial',
		});
		expect(restyled).toMatchObject({
			base: '東京',
			annotation: 'とうけい',
			alignment: 'left',
			raisePt: 3,
			sizePt: 6,
			language: 'en-US',
			fontFamily: 'Arial',
		});
		expect(rubyBaseRuns(restyled)[0]!.bold).toBe(true);
		const cleared = restyleRubyGuide(restyled, { fontFamily: '' });
		expect(cleared.fontFamily).toBeUndefined();
		expect(cleared.sourceXml).not.toContain('rFonts');
	});

	it('takes the theme font off a reading that is given a font by name', () => {
		const themed = '<w:rFonts w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia"/>';
		const xml = guide().sourceXml.replace(
			/<w:rt><w:r>(<w:rPr>)?/,
			(_, props) => `<w:rt><w:r><w:rPr>${themed}${props ? '' : '</w:rPr>'}`,
		);
		const read = parseRuby(parseXml(xml).documentElement)!;
		const restyled = restyleRubyGuide(read, { fontFamily: 'Arial' });
		expect(restyled.fontFamily).toBe('Arial');
		expect(restyled.sourceXml).not.toMatch(/asciiTheme|eastAsiaTheme/);
	});

	it('saves a guide shared by an earlier version, which does not state the reading font', () => {
		const { fontFamily, ...earlier } = restyleRubyGuide(guide(), { fontFamily: 'Arial' });
		expect(fontFamily).toBe('Arial');
		const doc = parseXml(
			'<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>',
		);
		expect(writeRuby(doc, earlier).localName).toBe('ruby');
		expect(() => writeRuby(doc, { ...earlier, fontFamily: 'Courier' })).toThrow(
			/no longer matches/,
		);
	});

	it('keeps properties it does not know, such as dirty, after the known ones', () => {
		const xml = guide().sourceXml.replace('</w:rubyPr>', '<w:dirty w:val="1"/></w:rubyPr>');
		const source = parseRuby(parseXml(xml).documentElement)!;
		const restyled = restyleRubyGuide(source, { language: 'ja-JP', sizePt: 7 });
		const names = elements(parseXml(restyled.sourceXml).getElementsByTagName('w:rubyPr')[0]!);
		expect(names.map((c) => c.localName).at(-1)).toBe('dirty');
		expect(restyled).toMatchObject({ language: 'ja-JP', sizePt: 7 });
	});

	it('bounds sizes read from a file', () => {
		const xml = guide().sourceXml.replace('w:val="12"', 'w:val="60000"');
		const read = parseRuby(parseXml(xml).documentElement)!;
		expect(read.sizePt === undefined || read.sizePt <= 1638).toBe(true);
		expect(Object.values(read).filter((v) => typeof v === 'number' && v > 1638)).toEqual([]);
	});

	it('keeps unknown base run properties when the guide is taken apart', () => {
		const xml = guide().sourceXml.replace(
			'<w:rPr><w:b/>',
			'<w:rPr><w:b/><w14:glow xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:rad="63500"/>',
		);
		const read = parseRuby(parseXml(xml).documentElement);
		expect(read).toBeDefined();
		expect(rubyBaseRuns(read!)[0]!.sourceRunPropertiesXml).toContain('glow');
	});

	it('resizes the runs of a reading Word made, which it draws at their own size', () => {
		const xml =
			'<w:ruby xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="18"/><w:hpsRaise w:val="34"/><w:hpsBaseText w:val="36"/><w:lid w:val="ja-JP"/></w:rubyPr><w:rt><w:r><w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="18"/><w:szCs w:val="18"/><w:lang w:val="en-US"/></w:rPr><w:t>a</w:t></w:r></w:rt><w:rubyBase><w:r><w:rPr><w:sz w:val="36"/></w:rPr><w:t>b</w:t></w:r></w:rubyBase></w:ruby>';
		const guide = restyleRubyGuide(parseRuby(parseXml(xml).documentElement)!, { sizePt: 5 });
		expect(guide.sourceXml).toContain(
			'<w:rFonts w:ascii="Calibri"/><w:sz w:val="10"/><w:szCs w:val="10"/><w:lang w:val="en-US"/>',
		);
		expect(guide.sourceXml).toContain('<w:sz w:val="36"/>');
	});

	it('has the size and offset Word 16 gives each base size', () => {
		expect([8, 9, 10.5, 11, 20, 72].map(rubyDefaults)).toEqual([
			{ sizePt: 4, raisePt: 7 },
			{ sizePt: 4.5, raisePt: 8 },
			{ sizePt: 5, raisePt: 9 },
			{ sizePt: 5.5, raisePt: 10 },
			{ sizePt: 10, raisePt: 19 },
			{ sizePt: 36, raisePt: 71 },
		]);
	});
});
