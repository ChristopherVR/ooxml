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

interface Extra {
	files?: Record<string, string | Uint8Array>;
	relationships?: string[];
	/** The body of a second entry of the same name, gallery and category. */
	second?: string;
	index?: number;
}
async function opened(body: string, extra: Extra = {}) {
	const part = (content: string) =>
		`<w:docPart><w:docPartPr><w:name w:val="Entry"/><w:category><w:name w:val="General"/><w:gallery w:val="docParts"/></w:category></w:docPartPr><w:docPartBody>${content}</w:docPartBody></w:docPart>`;
	const zip = new JSZip();
	const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="emf" ContentType="image/x-emf"/><Default Extension="jpg" ContentType="image/jpg"/><Override PartName="/word/document.xml" ContentType="${type}.document.main+xml"/></Types>`,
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
		`<w:glossaryDocument ${spaces}><w:docParts>${part(body)}${extra.second === undefined ? '' : part(extra.second)}</w:docParts></w:glossaryDocument>`,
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
			...(extra.relationships ?? []),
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
	for (const [path, data] of Object.entries(extra.files ?? {})) zip.file(path, data);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const entry = must(model.glossary?.[extra.index ?? 0]);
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

	it.each([
		['image9.emf', 'image/x-emf'],
		['image9.jpg', 'image/jpeg'],
	])('bring the picture %s as %s', async (name, contentType) => {
		const { content } = await opened(p(picture('rId9')), {
			files: { [`word/glossary/media/${name}`]: PNG },
			relationships: [relationship('rId9', 'image', `media/${name}`)],
		});
		const types: string[] = [];
		const newPartName = (type: string) => `word/media/own.${types.push(type)}`;
		const { media, partial } = content.place(placement({ newPartName }));
		expect(partial).toBe(false);
		expect(types).toEqual([contentType]);
		expect(media).toMatchObject([{ contentType }]);
	});

	it('leave an empty picture part behind', async () => {
		const { content } = await opened(p(run('text') + picture('rId9')), {
			files: { 'word/glossary/media/empty.png': new Uint8Array() },
			relationships: [relationship('rId9', 'image', 'media/empty.png')],
		});
		expect(content.place(placement())).toMatchObject({ partial: true, media: [] });
	});

	it('are those of the second of two entries that share a name', async () => {
		const { content } = await opened(p(run('first') + NOTE), {
			second: p(run('second') + NOTE),
			index: 1,
		});
		expect((content.place(placement()).blocks[0] as Paragraph).runs[0]!.text).toBe('second');
	});

	it('bring the levels of its list, once for all its paragraphs', async () => {
		const item = `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr></w:pPr>${run('item')}</w:p>`;
		const { entry, content } = await opened(item + item, {
			files: {
				'word/glossary/numbering.xml': `<w:numbering ${spaces}><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="4"/><w:numFmt w:val="lowerRoman"/><w:lvlText w:val="%1)"/></w:lvl></w:abstractNum><w:num w:numId="5"><w:abstractNumId w:val="1"/></w:num></w:numbering>`,
			},
			relationships: [relationship('rId9', 'numbering', 'numbering.xml')],
		});
		expect(entry.partial).toBe(true);
		const added: unknown[] = [];
		const placed = content.place(placement({ newList: (levels) => 40 + added.push(levels) }));
		expect(placed.partial).toBe(false);
		expect(added).toMatchObject([[{ level: 0, start: 4, numFmt: 'lowerRoman', lvlText: '%1)' }]]);
		expect(placed.blocks).toMatchObject([
			{ numbering: { numId: 41, level: 0 } },
			{ numbering: { numId: 41, level: 0 } },
		]);
		const without = content.place(placement());
		expect(without.partial).toBe(true);
		expect(without.blocks[0]).not.toHaveProperty('numbering');
	});

	it('say that the link of a comment is left out, and keep its formatting', async () => {
		const comment = `<w:comments ${spaces}><w:comment w:id="0" w:author="Ada">${p(`<w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r><w:hyperlink r:id="rId1">${run('link')}</w:hyperlink>`)}</w:comment></w:comments>`;
		const { content } = await opened(p(run('text') + COMMENT), {
			files: { 'word/glossary/comments.xml': comment },
		});
		const placed = content.place(placement());
		expect(placed.partial).toBe(true);
		expect(placed.comments).toMatchObject([
			{ text: 'boldlink', displayRuns: [{ text: 'bold', bold: true }, { text: 'link' }] },
		]);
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
