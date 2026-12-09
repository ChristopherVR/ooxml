import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './index';
import { expectParagraph } from './test-support/access';
import { WORD_NS } from './xml';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const W16SE = 'http://schemas.microsoft.com/office/word/2015/wordml/symex';
// As Word 2016 and later save an emoji typed in Calibri (Aix-Marseille University's thesis template).
const EMOJI =
	'<w:r><w:rPr><mc:AlternateContent><mc:Choice Requires="w16se"><w:rFonts w:cstheme="minorHAnsi"/></mc:Choice>' +
	'<mc:Fallback><w:rFonts w:ascii="Segoe UI Emoji" w:hAnsi="Segoe UI Emoji"/></mc:Fallback></mc:AlternateContent>' +
	'<w:sz w:val="22"/></w:rPr><mc:AlternateContent><mc:Choice Requires="w16se">' +
	'<w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F60A"/></mc:Choice>' +
	'<mc:Fallback><w:t>😊</w:t></mc:Fallback></mc:AlternateContent></w:r>';

async function load(body: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}" xmlns:mc="${MC}" xmlns:w16se="${W16SE}" mc:Ignorable="w16se"><w:body><w:p>${body}</w:p><w:sectPr/></w:body></w:document>`,
	);
	const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return { loaded, paragraph: expectParagraph(loaded.model.blocks[0]) };
}

describe('emoji Word writes with a fallback', () => {
	const body = `<w:r><w:t xml:space="preserve">Good luck </w:t></w:r>${EMOJI}`;

	it('reads the fallback character', async () => {
		const { paragraph } = await load(body);
		expect(paragraph.runs.map((run) => run.text)).toEqual(['Good luck ', '😊']);
	});

	it('keeps the emoji as Word wrote it when text beside it is edited', async () => {
		const { loaded, paragraph } = await load(body);
		paragraph.runs[0] = { ...paragraph.runs[0]!, text: 'Good luck to you ' };
		const bytes = await loaded.save(loaded.model);
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).toContain(EMOJI);
		const reopened = expectParagraph((await loadDocx(bytes)).model.blocks[0]);
		expect(reopened.runs.map((run) => run.text)).toEqual(['Good luck to you ', '😊']);
	});

	it('writes the new text when the emoji run itself is edited', async () => {
		const { loaded, paragraph } = await load(body);
		paragraph.runs[1] = { ...paragraph.runs[1]!, text: '😊!' };
		const bytes = await loaded.save(loaded.model);
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).not.toContain('w16se:symEx');
		expect(expectParagraph((await loadDocx(bytes)).model.blocks[0]).runs.at(-1)?.text).toBe('😊!');
	});
});
