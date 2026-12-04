import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx, saveDocx } from './index';
import type { Paragraph } from './model';
import { mapBlockParagraphs } from './document-paragraphs';
import { tocBookmarks, tocEntries } from './table-of-contents';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const BODY =
	`<w:p>${run('Before')}</w:p>` +
	'<w:bookmarkStart w:id="1" w:name="_Toc1"/>' +
	`<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${run('Part one')}</w:p>` +
	'<w:bookmarkEnd w:id="1"/>' +
	`<w:tbl><w:tr><w:tc><w:p>${run('a')}</w:p><w:bookmarkStart w:id="2" w:name="Cell"/><w:p>${run('b')}</w:p><w:bookmarkEnd w:id="2"/></w:tc></w:tr></w:tbl>` +
	`<w:p>${run('After')}</w:p>` +
	'<w:bookmarkStart w:id="3" w:name="Tail"/><w:bookmarkEnd w:id="3"/>';

async function load(body = BODY) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	const bytes = await zip.generateAsync({ type: 'uint8array' });
	return { bytes, ...(await loadDocx(bytes)) };
}

const documentXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');

describe('bookmarks whose start sits between blocks', () => {
	it('names the paragraph each one opens without making it a paragraph bookmark', async () => {
		const { model } = await load();
		expect(model.blockBookmarks).toEqual([
			['_Toc1', 'p1'],
			['Cell', 't2-r0c0p1'],
			// Nothing follows: the bookmark goes to the last paragraph.
			['Tail', 'p3'],
		]);
		expect(model.blocks.some((block) => block.type === 'paragraph' && block.bookmarks)).toBe(false);
	});

	it('saves an unchanged document byte for byte', async () => {
		const { bytes, model } = await load();
		expect(await saveDocx(model)).toEqual(bytes);
	});

	it('keeps the markers where they are, once each, when the paragraphs are edited', async () => {
		const { model } = await load();
		model.blocks = mapBlockParagraphs(model.blocks, (paragraph) => ({
			...paragraph,
			runs: [{ text: `${paragraph.id} edited` }],
		}));
		const xml = await documentXml(await saveDocx(model));
		expect(xml).toContain(
			'<w:bookmarkStart w:id="1" w:name="_Toc1"/><w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>p1 edited</w:t></w:r></w:p><w:bookmarkEnd w:id="1"/>',
		);
		expect(xml.match(/w:name="_Toc1"/g)).toHaveLength(1);
		expect(xml).toContain(
			'<w:bookmarkStart w:id="2" w:name="Cell"/><w:p><w:r><w:t>t2-r0c0p1 edited</w:t></w:r></w:p><w:bookmarkEnd w:id="2"/>',
		);
		expect(xml.match(/w:name="Tail"/g)).toHaveLength(1);
		const reloaded = await loadDocx(await saveDocx(model));
		expect(reloaded.model.blockBookmarks).toEqual(model.blockBookmarks);
	});

	it('reuses the _Toc bookmark before a heading for its table of contents entry', async () => {
		const { model } = await load();
		const heading = model.blocks[1] as Paragraph;
		const { bookmarks, added } = tocBookmarks(model, tocEntries(model));
		expect(bookmarks.get(heading.id)).toBe('_Toc1');
		expect(added.size).toBe(0);
	});
});
