import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './index';
import { keepUntouchedMarkup } from './save-part-splice';
import { WORD_NS } from './xml';

const W = `xmlns:w="${WORD_NS}"`;

describe('keeping the bytes a part writer left as they were', () => {
	it('keeps every element the writer did not change, and takes the changed ones', () => {
		const source = `﻿<?xml version="1.0"?>\r\n<w:hdr ${W}><w:p><w:pPr><w:jc w:val='left' /></w:pPr><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:rPr><w:b /></w:rPr><w:t>Two</w:t></w:r><w:r><w:t>Kept &#xA;run</w:t></w:r></w:p></w:hdr>`;
		const written = `<?xml version="1.0"?>\n<w:hdr ${W}><w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>TwoX</w:t></w:r><w:r><w:t>Kept &#10;run</w:t></w:r></w:p></w:hdr>`;
		expect(keepUntouchedMarkup(source, written)).toBe(
			`﻿<?xml version="1.0"?>\r\n<w:hdr ${W}><w:p><w:pPr><w:jc w:val='left' /></w:pPr><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:rPr><w:b /></w:rPr><w:t>TwoX</w:t></w:r><w:r><w:t>Kept &#xA;run</w:t></w:r></w:p></w:hdr>`,
		);
	});

	it('walks into a page number control of a footer', () => {
		// 2056: the typed paragraph is in a w:sdt; the whole control took the written markup.
		const control = (text: string, close: string) =>
			`<w:ftr ${W}><w:sdt><w:sdtPr><w:id w:val="-7"${close}</w:sdtPr><w:sdtContent><w:p><w:pPr><w:jc w:val="right"${close}</w:pPr><w:r><w:t>${text}</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"${close}</w:r></w:p></w:sdtContent></w:sdt></w:ftr>`;
		expect(keepUntouchedMarkup(control('Page', ' />'), control('PageX', '/>'))).toBe(
			control('Page', ' />').replace('<w:t>Page</w:t>', '<w:t>PageX</w:t>'),
		);
	});

	it('keeps a part with CR LF line ends inside it', () => {
		// EndNote breaks a citation's w:fldData into CR LF lines in notes too: the whole part was
		// written again.
		const data = (close: string) =>
			`<w:r><w:fldChar w:fldCharType="begin"><w:fldData xml:space="preserve">PEVu\r\nZE5v\r\n</w:fldData></w:fldChar></w:r><w:r><w:rPr><w:b${close}</w:rPr><w:t>(Smith)</w:t></w:r>`;
		const source = `<?xml version="1.0"?>\r\n<w:ftr ${W}><w:p>${data(' />')}</w:p>\r\n<w:p><w:r><w:t>Two</w:t></w:r></w:p></w:ftr>`;
		const written = `<?xml version="1.0"?>\n<w:ftr ${W}><w:p>${data('/>').replaceAll('\r\n', '\n')}</w:p>\n<w:p><w:r><w:t>TwoX</w:t></w:r></w:p></w:ftr>`;
		expect(keepUntouchedMarkup(source, written)).toBe(source.replace('Two<', 'TwoX<'));
	});

	it('takes the written part when the root or its elements do not line up', () => {
		const source = `<w:hdr ${W}><w:p><w:r><w:t>One</w:t></w:r></w:p></w:hdr>`;
		const added = `<w:hdr ${W}><w:p><w:r><w:t>One</w:t></w:r></w:p><w:p/></w:hdr>`;
		const declared = `<w:hdr ${W} xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:p><w:r><w:t>Two</w:t></w:r></w:p></w:hdr>`;
		expect(keepUntouchedMarkup(source, added)).toBe(added);
		expect(keepUntouchedMarkup(source, declared)).toBe(declared);
	});

	it('writes a field code or text with no XML space at its edges without xml:space', async () => {
		// 2084, 86, 90: Word writes `<w:instrText>PAGE</w:instrText>` and `<w:t>Erreur\u00a0</w:t>`;
		// typing beside them gave both an xml:space="preserve" they do not need.
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document ${W}><w:body><w:p><w:r><w:t>Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>Erreur\u00a0</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
		);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const model = structuredClone(loaded.model);
		const paragraph = model.blocks[0]!;
		if (paragraph.type !== 'paragraph') throw new Error('expected a paragraph');
		paragraph.runs[0] = { ...paragraph.runs[0]!, text: 'Folio ' };
		const saved = await JSZip.loadAsync(await loaded.save(model));
		const xml = await saved.file('word/document.xml')!.async('string');
		expect(xml).toContain('<w:instrText>PAGE</w:instrText>');
		expect(xml).toContain('<w:t>Erreur\u00a0</w:t>');
		expect(xml).toContain('<w:t xml:space="preserve">Folio </w:t>');
	});

	it('writes back only the footnote typed into', async () => {
		// 2056: a letter typed into one endnote rewrote all 45 kB of endnotes.xml.
		const note = (id: number, text: string) =>
			`<w:footnote w:id="${id}"><w:p><w:pPr><w:pStyle w:val="FootnoteText" /></w:pPr><w:r><w:rPr><w:vertAlign w:val="superscript" /></w:rPr><w:footnoteRef /></w:r><w:r><w:t xml:space="preserve"> ${text}</w:t></w:r></w:p></w:footnote>`;
		const notes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:footnotes ${W}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator /></w:r></w:p></w:footnote>${note(1, 'First note')}${note(2, 'Second note')}</w:footnotes>`;
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document ${W}><w:body><w:p><w:r><w:t>Text</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p><w:sectPr/></w:body></w:document>`,
		);
		zip.file('word/footnotes.xml', notes);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const model = structuredClone(loaded.model);
		const second = model.footnotes!.find((each) => each.id === '2')!;
		const paragraph = second.blocks[0]!;
		if (paragraph.type !== 'paragraph') throw new Error('expected a paragraph');
		const at = paragraph.runs.findIndex((run) => run.text.includes('Second'));
		paragraph.runs[at] = { ...paragraph.runs[at]!, text: paragraph.runs[at]!.text + 'X' };
		const saved = await JSZip.loadAsync(await loaded.save(model));
		const xml = await saved.file('word/footnotes.xml')!.async('string');
		expect(xml).toContain('Second noteX');
		expect(xml.startsWith(notes.slice(0, notes.indexOf(note(2, 'Second note'))))).toBe(true);
		expect(xml.endsWith('</w:footnotes>')).toBe(true);
	});
});
