// A building block taken from the glossary part with its pictures, links, notes and comments.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { readGlossaryEntryContent, type GlossaryPlacement, type Paragraph } from './index';
import { loadDocx } from './parse';
import { must } from './test-support/access';
import { REL_NS, WORD_NS } from './xml';

const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const p = (content: string) => `<w:p>${content}</w:p>`;
const picture = (id: string) =>
	`<w:r><w:drawing><wp:inline><wp:extent cx="9525" cy="9525"/><wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${id}"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const spaces = `xmlns:w="${WORD_NS}" xmlns:r="${REL_NS}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"`;
const PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 1, 2, 3]);
const relationship = (id: string, type: string, target: string, external = false) =>
	`<Relationship Id="${id}" Type="${REL_NS}/${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`;
const relationships = (...items: string[]) =>
	`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.join('')}</Relationships>`;

async function opened(body: string) {
	const zip = new JSZip();
	const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="${type}.document.main+xml"/></Types>`,
	);
	zip.file(
		'_rels/.rels',
		relationships(relationship('rId1', 'officeDocument', 'word/document.xml')),
	);
	zip.file(
		'word/document.xml',
		`<w:document ${spaces}><w:body>${p(run('x'))}</w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		relationships(relationship('rId1', 'glossaryDocument', 'glossary/document.xml')),
	);
	zip.file(
		'word/glossary/document.xml',
		`<w:glossaryDocument ${spaces}><w:docParts><w:docPart><w:docPartPr><w:name w:val="Entry"/><w:category><w:name w:val="General"/><w:gallery w:val="docParts"/></w:category></w:docPartPr><w:docPartBody>${body}</w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>`,
	);
	zip.file(
		'word/glossary/_rels/document.xml.rels',
		relationships(
			relationship('rId1', 'image', 'media/image1.png'),
			relationship('rId2', 'hyperlink', 'https://link.example/', true),
			relationship('rId3', 'hyperlink', 'javascript:alert(1)', true),
			relationship('rId4', 'image', 'media/missing.png'),
			relationship('rId5', 'footnotes', 'footnotes.xml'),
			relationship('rId6', 'comments', 'comments.xml'),
		),
	);
	zip.file('word/glossary/media/image1.png', PNG);
	zip.file(
		'word/glossary/footnotes.xml',
		`<w:footnotes ${spaces}><w:footnote w:id="4">${p(run('note') + picture('rId1'))}</w:footnote></w:footnotes>`,
	);
	zip.file(
		'word/glossary/_rels/footnotes.xml.rels',
		relationships(relationship('rId1', 'image', 'media/image1.png')),
	);
	zip.file(
		'word/glossary/comments.xml',
		`<w:comments ${spaces}><w:comment w:id="0" w:author="Ann">${p(run('why?'))}</w:comment></w:comments>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const entry = must(model.glossary?.[0]);
	return { entry, content: must(await readGlossaryEntryContent(model, entry)) };
}
const placement = (more: Partial<GlossaryPlacement> = {}): GlossaryPlacement => {
	let next = 0;
	return {
		prefix: 'new-',
		newPartName: () => `word/media/own${++next}.png`,
		newNoteId: () => `n${++next}`,
		newCommentId: () => `c${++next}`,
		...more,
	};
};
const NOTE = '<w:r><w:footnoteReference w:id="4"/></w:r>';
const COMMENT = `<w:commentRangeStart w:id="0"/>${run('said')}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>`;

describe('the parts of a building block', () => {
	it('come with it under names and ids of the document', async () => {
		const link = `<w:hyperlink r:id="rId2">${run('link')}</w:hyperlink>`;
		const { entry, content } = await opened(p(picture('rId1') + link + NOTE + COMMENT));
		expect(entry.partial).toBe(true);
		const placed = content.place(placement());
		expect(placed.partial).toBe(false);
		// One picture part, which the text and the note show.
		expect(placed.media).toEqual([
			{ partName: expect.stringMatching(/own/), bytes: PNG, contentType: 'image/png' },
		]);
		const { runs, id } = placed.blocks[0] as Paragraph;
		expect(id).toMatch(/^new-/);
		const { partName } = placed.media[0]!;
		expect(runs.find((each) => each.image)!.image).toMatchObject({ relId: '', partName });
		expect(runs.find((each) => each.link)!.link).toEqual({ href: 'https://link.example/' });
		const [note] = placed.footnotes;
		expect(runs.find((each) => each.noteReference)!.noteReference!.id).toBe(note!.id);
		expect((note!.blocks[0] as Paragraph).runs.find((each) => each.image)!.image!.partName).toBe(
			partName,
		);
		expect(placed.comments).toMatchObject([{ author: 'Ann', text: 'why?' }]);
		expect(runs.find((each) => each.text === 'said')!.commentIds).toEqual([placed.comments[0]!.id]);
	});

	it('get new ids in each copy', async () => {
		const { content } = await opened(p(run('text') + NOTE));
		const ids = placement();
		const [first, second] = [content.place(ids), content.place({ ...ids, prefix: 'other-' })];
		expect(first.footnotes[0]!.id).not.toBe(second.footnotes[0]!.id);
		expect(first.blocks[0]!.id).not.toBe(second.blocks[0]!.id);
	});

	it.each([
		['a link of another kind', `<w:hyperlink r:id="rId3">${run('link')}</w:hyperlink>`],
		['a picture that is not in the package', picture('rId4')],
		['a chart or another related part', '<w:subDoc r:id="rId1"/>'],
	])('are said to be left out: %s', async (_name, inner) => {
		const { content } = await opened(p(run('text') + inner));
		const placed = content.place(placement());
		expect(placed.partial).toBe(true);
		expect(placed.media).toEqual([]);
		expect(JSON.stringify(placed.blocks)).not.toMatch(/javascript|missing/);
		expect((placed.blocks[0] as Paragraph).runs[0]!.text).toBe('text');
	});

	it('stay behind where the text cannot have them', async () => {
		const { content } = await opened(p(run('text') + NOTE + COMMENT));
		const placed = content.place(placement({ newNoteId: undefined, newCommentId: undefined }));
		expect(placed).toMatchObject({ partial: true, footnotes: [], comments: [] });
		const { runs } = placed.blocks[0] as Paragraph;
		expect(runs.some((each) => each.noteReference || each.commentIds)).toBe(false);
		expect(runs.map((each) => each.text).join('')).toBe('textsaid');
	});
});
