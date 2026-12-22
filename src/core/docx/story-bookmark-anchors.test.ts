import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from './index';
import type { DocumentModel, Paragraph } from './model';
import { paragraphAnchors, type TextAnchor } from './text-anchors';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const start = (id: number, name: string) => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>`;
const end = (id: number) => `<w:bookmarkEnd w:id="${id}"/>`;
const MARK = '<w:r><w:footnoteRef/></w:r>';

/** A document whose header and only footnote hold `story`; the note starts with its number. */
async function load(story: string, note = story) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body><w:p>${run('Body')}<w:r><w:footnoteReference w:id="2"/></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr></w:body></w:document>`,
	);
	zip.file('word/header1.xml', `<w:hdr xmlns:w="${W}">${story}</w:hdr>`);
	zip.file(
		'word/footnotes.xml',
		`<w:footnotes xmlns:w="${W}"><w:footnote w:id="1"><w:p>${start(0, 'other')}${run('Other')}${end(0)}</w:p></w:footnote><w:footnote w:id="2">${note}</w:footnote></w:footnotes>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/header" Target="header1.xml"/><Relationship Id="rId2" Type="${R}/footnotes" Target="footnotes.xml"/></Relationships>`,
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}
type Loaded = Awaited<ReturnType<typeof load>>;

async function saved(loaded: Loaded, model: DocumentModel, part: string): Promise<string> {
	const zip = await JSZip.loadAsync(await loaded.save(model));
	return zip.file(part)!.async('string');
}
const header = (model: DocumentModel) =>
	model.sections![0]!.headers!.default!.blocks as Paragraph[];
const note = (model: DocumentModel) =>
	model.footnotes!.find(({ id }) => id === '2')!.blocks as Paragraph[];
const anchors = (paragraph: Paragraph) =>
	(paragraph.bookmarkAnchors?.anchors ?? []).map(
		({ name, edge, offset, block }) => `${edge} ${name} ${offset}${block ? ' block' : ''}`,
	);
const moved = (paragraph: Paragraph, text: string, list: TextAnchor[]): Paragraph => {
	const runs = [{ text }];
	return { ...paragraph, runs, bookmarkAnchors: paragraphAnchors(runs, list) };
};

describe('bookmarks in headers, footers and notes', () => {
	const SPAN = `<w:p>${run('One ')}${start(3, 'span')}${run('two')}</w:p><w:p>${run('three')}${end(3)}${run(' four')}</w:p>`;

	it('are read at their characters, also from one paragraph to another', async () => {
		const { model } = await load(SPAN, SPAN.replace('<w:p>', `<w:p>${MARK}`));
		expect(header(model).map(anchors)).toEqual([['start span 4'], ['end span 5']]);
		expect(note(model).map(anchors)).toEqual([['start span 5'], ['end span 5']]);
		expect(model.warnings.join('\n')).not.toMatch(/Bookmarks in/);
	});

	it('are saved where an edit moved them', async () => {
		const loaded = await load(SPAN);
		const [first, second] = header(loaded.model);
		// An "a" typed beside another: comparing the text could not tell on which side of the edge.
		const edited = [
			moved(first!, 'One twoo', [{ name: 'span', edge: 'start', offset: 7 }]),
			moved(second!, 'three four', [{ name: 'span', edge: 'end', offset: 2 }]),
		];
		const [section] = loaded.model.sections!;
		const content = section!.headers!.default!;
		const xml = await saved(
			loaded,
			{
				...loaded.model,
				sections: [{ ...section!, headers: { default: { ...content, blocks: edited } } }],
			},
			'word/header1.xml',
		);
		expect(xml).toMatch(/One two<\/w:t>.*bookmarkStart w:id="3" w:name="span".*>o<\/w:t>/s);
		expect(xml).toMatch(/>th<\/w:t>.*bookmarkEnd w:id="3".*>ree four<\/w:t>/s);
	});

	it('are deleted from a note with their text, and leave the other notes alone', async () => {
		const loaded = await load(`<w:p>${run('h')}</w:p>`, SPAN);
		const [first] = note(loaded.model);
		// What the editor gives for a paragraph that lost its last bookmark.
		const runs = [{ text: 'One ' }];
		const rest = { ...first!, runs, bookmarks: [], bookmarkAnchors: paragraphAnchors(runs, []) };
		const xml = await saved(
			loaded,
			{
				...loaded.model,
				footnotes: loaded.model.footnotes!.map((item) =>
					item.id === '2' ? { ...item, blocks: [rest] } : item,
				),
			},
			'word/footnotes.xml',
		);
		expect(xml).not.toContain('w:id="3"');
		expect(xml).toMatch(/w:name="other".*Other.*bookmarkEnd w:id="0"/s);
	});

	it('fall back to comparing the text when the runs are not those of the anchors', async () => {
		const loaded = await load(`<w:p>${run('One ')}${start(3, 'two')}${run('two')}${end(3)}</w:p>`);
		const [first] = header(loaded.model);
		const [section] = loaded.model.sections!;
		const content = section!.headers!.default!;
		const blocks = [{ ...first!, runs: [{ text: 'Number One two' }] }];
		const xml = await saved(
			loaded,
			{
				...loaded.model,
				sections: [{ ...section!, headers: { default: { ...content, blocks } } }],
			},
			'word/header1.xml',
		);
		expect(xml).toMatch(/Number One <\/w:t>.*w:name="two".*>two<\/w:t>.*bookmarkEnd w:id="3"/s);
	});
});
