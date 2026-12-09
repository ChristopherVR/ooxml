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

	it('keeps the emoji when text is added after it in its own run', async () => {
		const { loaded, paragraph } = await load(body);
		paragraph.runs[1] = { ...paragraph.runs[1]!, text: '😊!' };
		const bytes = await loaded.save(loaded.model);
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).toContain('w16se:symEx');
		expect(xml).toContain('</mc:AlternateContent><w:t>!</w:t>');
		expect(expectParagraph((await loadDocx(bytes)).model.blocks[0]).runs.at(-1)?.text).toBe('😊!');
	});

	it('writes the new text when the emoji itself is replaced', async () => {
		const { loaded, paragraph } = await load(body);
		paragraph.runs[1] = { ...paragraph.runs[1]!, text: '😀' };
		const bytes = await loaded.save(loaded.model);
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).not.toContain('w16se:symEx');
		expect(expectParagraph((await loadDocx(bytes)).model.blocks[0]).runs.at(-1)?.text).toBe('😀');
	});

	it('keeps each emoji of a mixed run when the text beside them is edited, and reopens', async () => {
		// One w:r holding text, an emoji, more text and a second emoji.
		const symbol = (code: string, char: string) =>
			`<mc:AlternateContent><mc:Choice Requires="w16se"><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="${code}"/></mc:Choice><mc:Fallback><w:t>${char}</w:t></mc:Fallback></mc:AlternateContent>`;
		const mixed = `<w:r><w:t xml:space="preserve">Hi </w:t>${symbol('1F60A', '😊')}<w:t xml:space="preserve"> and </w:t>${symbol('1F44D', '👍')}</w:r>`;
		const { loaded, paragraph } = await load(mixed);
		expect(paragraph.runs.map((run) => run.text)).toEqual(['Hi 😊 and 👍']);
		paragraph.runs[0] = { ...paragraph.runs[0]!, text: 'Hello 😊 and also 👍' };
		const bytes = await loaded.save(loaded.model);
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).toContain(
			`<w:t xml:space="preserve">Hello </w:t>${symbol('1F60A', '😊')}<w:t xml:space="preserve"> and also </w:t>${symbol('1F44D', '👍')}`,
		);
		const reopened = expectParagraph((await loadDocx(bytes)).model.blocks[0]);
		expect(reopened.runs.map((run) => run.text)).toEqual(['Hello 😊 and also 👍']);
	});

	it('reads only the emoji shape: other alternate content is not taken as text', async () => {
		const other =
			'<w:r><mc:AlternateContent><mc:Choice Requires="w14"><w:t>new</w:t></mc:Choice><mc:Fallback><w:t>old</w:t></mc:Fallback></mc:AlternateContent></w:r>';
		const { paragraph } = await load(`<w:r><w:t>A</w:t></w:r>${other}`);
		expect(paragraph.runs.map((run) => run.text).join('')).not.toContain('old');
	});

	it('keeps the emoji where an equal one typed beside it makes the match ambiguous', async () => {
		const { loaded, paragraph } = await load(body);
		paragraph.runs[1] = { ...paragraph.runs[1]!, text: '😊😊' };
		const bytes = await loaded.save(loaded.model);
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		// The unchanged start keeps the first; the typed one is plain text.
		expect(xml.match(/w16se:symEx/g)).toHaveLength(1);
		expect(xml).toContain('</mc:AlternateContent><w:t>😊</w:t>');
		expect(expectParagraph((await loadDocx(bytes)).model.blocks[0]).runs.at(-1)?.text).toBe('😊😊');
	});
});
