import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './index';
import type { DocumentModel, Paragraph } from './model';
import { expectParagraph } from './test-support/access';
import { anchorBasis, type TextAnchor } from './text-anchors';
import { storyBookmarkWarnings } from './bookmark-anchors';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const start = (id: number, name: string) => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>`;
const end = (id: number) => `<w:bookmarkEnd w:id="${id}"/>`;

async function load(bodyXml: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${bodyXml}<w:sectPr/></w:body></w:document>`,
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

async function savedBody(
	loaded: Awaited<ReturnType<typeof load>>,
	model: DocumentModel,
): Promise<string> {
	const zip = await JSZip.loadAsync(await loaded.save(model));
	const xml = await zip.file('word/document.xml')!.async('string');
	return xml.slice(xml.indexOf('<w:body>'), xml.indexOf('<w:sectPr'));
}

/** Paragraph text with `[name` and `name]` where each bookmark marker sits. */
function bracketed(xml: string): string[] {
	const names = new Map<string, string>();
	return [...xml.matchAll(/<w:p\b[\s\S]*?<\/w:p>/g)].map(([paragraph]) =>
		[
			...paragraph.matchAll(
				/<w:bookmarkStart w:id="(\d+)" w:name="([^"]+)"\/>|<w:bookmarkEnd w:id="(\d+)"\/>|<w:t[^>]*>([^<]*)<\/w:t>/g,
			),
		]
			.map(([, id, name, endId, text]) => {
				if (name) {
					names.set(id!, name);
					return `[${name}`;
				}
				if (endId) return `${names.get(endId) ?? `?${endId}`}]`;
				return text ?? '';
			})
			.join(''),
	);
}

/** Every bookmark id of `xml` has one start and one end, and each name one id. */
function expectPairs(xml: string) {
	const starts = [...xml.matchAll(/<w:bookmarkStart w:id="(\d+)" w:name="([^"]+)"/g)];
	const ends = [...xml.matchAll(/<w:bookmarkEnd w:id="(\d+)"/g)].map(([, id]) => id);
	expect(new Set(starts.map(([, id]) => id)).size).toBe(starts.length);
	expect(new Set(starts.map(([, , name]) => name)).size).toBe(starts.length);
	expect(ends.sort()).toEqual(starts.map(([, id]) => id).sort());
}

/** A paragraph with new text and anchors, as the editor hands it over after an edit. */
function edited(paragraph: Paragraph, text: string, anchors: TextAnchor[]): Paragraph {
	const runs = [{ text }];
	return {
		...paragraph,
		runs,
		bookmarks: anchors.filter((a) => a.edge === 'start' && !a.block).map((a) => a.name),
		bookmarkAnchors: { basis: anchorBasis(runs), anchors },
	};
}

const anchor = (name: string, edge: 'start' | 'end', offset: number): TextAnchor => ({
	name,
	edge,
	offset,
});

describe('bookmark anchors', () => {
	it('reads each bookmark edge at its character position', async () => {
		const loaded = await load(
			`<w:p>${run('Hello ')}${start(1, 'place')}${run('world')}${end(1)}${run(' and ')}` +
				`<w:hyperlink w:anchor="x">${start(2, 'linked')}${run('link')}</w:hyperlink>${run(' tail')}</w:p>` +
				`<w:p>${run('Next')}${end(2)}${run(' line')}</w:p>`,
		);
		const [first, second] = loaded.model.blocks.map(expectParagraph);
		expect(first!.bookmarks).toEqual(['place', 'linked']);
		expect(first!.bookmarkAnchors?.anchors).toEqual([
			anchor('place', 'start', 6),
			anchor('place', 'end', 11),
			anchor('linked', 'start', 16),
		]);
		expect(second!.bookmarkAnchors?.anchors).toEqual([anchor('linked', 'end', 4)]);
	});

	it('reads the end Word writes after a paragraph mark as a block anchor', async () => {
		// Word saves a bookmark around a whole paragraph, mark included, with its end between blocks.
		const loaded = await load(
			`<w:p>${start(0, 'WholePara')}${run('First paragraph')}</w:p>${end(0)}<w:p>${run('Second')}</w:p>`,
		);
		const first = expectParagraph(loaded.model.blocks[0]);
		expect(first.bookmarkAnchors?.anchors).toEqual([
			anchor('WholePara', 'start', 0),
			{ ...anchor('WholePara', 'end', 15), block: true },
		]);
	});

	it('writes a bookmark that grew around text typed inside it exactly', async () => {
		const loaded = await load(
			`<w:p>${run('Hello ')}${start(1, 'place')}${run('world')}${end(1)}${run(' here')}</w:p>`,
		);
		const paragraph = expectParagraph(loaded.model.blocks[0]);
		// "X" typed at the bookmark's start goes in, "Y" typed at its end stays out (Word's rule).
		const next = edited(paragraph, 'Hello XworldY here', [
			anchor('place', 'start', 6),
			anchor('place', 'end', 12),
		]);
		const xml = await savedBody(loaded, { ...loaded.model, blocks: [next] });
		expect(bracketed(xml)).toEqual(['Hello [placeXworldplace]Y here']);
		expect(xml).toContain('<w:bookmarkStart w:id="1" w:name="place"/>');
	});

	it('keeps the pair and its id when a split carries the end into a new paragraph', async () => {
		const loaded = await load(
			`<w:p>${run('One ')}${start(7, 'span')}${run('two three')}${end(7)}${run(' four')}</w:p>`,
		);
		const paragraph = expectParagraph(loaded.model.blocks[0]);
		const left = edited(paragraph, 'One two', [anchor('span', 'start', 4)]);
		const right = edited({ ...paragraph, id: 'new' }, ' three four', [anchor('span', 'end', 6)]);
		const xml = await savedBody(loaded, { ...loaded.model, blocks: [left, right] });
		expect(bracketed(xml)).toEqual(['One [spantwo', ' threespan] four']);
		expectPairs(xml);
		expect(xml).toContain('<w:bookmarkEnd w:id="7"/>');
	});

	it('moves an end from a joined paragraph into the one that remains', async () => {
		const loaded = await load(
			`<w:p>${run('One ')}${start(3, 'span')}${run('two')}</w:p><w:p>${run('Three')}${end(3)}${run(' four')}</w:p>`,
		);
		const first = expectParagraph(loaded.model.blocks[0]);
		const joined = edited(first, 'One twoThree four', [
			anchor('span', 'start', 4),
			anchor('span', 'end', 12),
		]);
		const xml = await savedBody(loaded, { ...loaded.model, blocks: [joined] });
		expect(bracketed(xml)).toEqual(['One [spantwoThreespan] four']);
		expectPairs(xml);
	});

	it('removes both markers of a deleted bookmark, also in another paragraph', async () => {
		const loaded = await load(
			`<w:p>${start(1, 'gone')}${run('One')}</w:p><w:p>${run('Two')}${end(1)}</w:p>`,
		);
		const [first, second] = loaded.model.blocks.map(expectParagraph);
		const xml = await savedBody(loaded, {
			...loaded.model,
			blocks: [edited(first!, 'One', []), edited(second!, 'Two', [])],
		});
		expect(xml).not.toContain('bookmark');
	});

	it('adds a bookmark at a character range with a new unique id', async () => {
		const loaded = await load(`<w:p>${start(5, 'old')}${run('Hello world')}${end(5)}</w:p>`);
		const paragraph = expectParagraph(loaded.model.blocks[0]);
		const next = edited(paragraph, 'Hello world', [
			anchor('old', 'start', 0),
			anchor('fresh', 'start', 2),
			anchor('fresh', 'end', 4),
			anchor('old', 'end', 11),
		]);
		const xml = await savedBody(loaded, { ...loaded.model, blocks: [next] });
		expect(bracketed(xml)).toEqual(['[oldHe[freshllfresh]o worldold]']);
		expectPairs(xml);
		expect(xml).toContain('<w:bookmarkStart w:id="6" w:name="fresh"/>');
	});

	it('writes an empty bookmark where the anchors put it', async () => {
		const loaded = await load(`<w:p>${run('Hello world')}</w:p>`);
		const paragraph = expectParagraph(loaded.model.blocks[0]);
		const next = edited(paragraph, 'Hello world', [
			anchor('here', 'start', 5),
			anchor('here', 'end', 5),
		]);
		const xml = await savedBody(loaded, { ...loaded.model, blocks: [next] });
		expect(bracketed(xml)).toEqual(['Hello[herehere] world']);
	});

	it('gives a new bookmark spanning paragraphs one id for both ends', async () => {
		const loaded = await load(`<w:p>${run('One')}</w:p><w:p>${run('Two')}</w:p>`);
		const [first, second] = loaded.model.blocks.map(expectParagraph);
		const xml = await savedBody(loaded, {
			...loaded.model,
			blocks: [
				edited(first!, 'One', [anchor('across', 'start', 1)]),
				edited(second!, 'Two', [anchor('across', 'end', 2)]),
			],
		});
		expect(bracketed(xml)).toEqual(['O[acrossne', 'Twacross]o']);
		expectPairs(xml);
	});

	it('moves bookmarks with a text diff when anchors were not kept up to date', async () => {
		const loaded = await load(
			`<w:p>${run('Hello ')}${start(1, 'place')}${run('world')}${end(1)}${run(' here')}</w:p>`,
		);
		const paragraph = expectParagraph(loaded.model.blocks[0]);
		// Code that edits runs without moving anchors leaves them measured against the old text.
		const next = { ...paragraph, runs: [{ text: 'Oh hello world here' }] };
		const xml = await savedBody(loaded, { ...loaded.model, blocks: [next] });
		expect(bracketed(xml)).toEqual(['Oh hello [placeworldplace] here']);
	});

	it('keeps the block end of a whole-paragraph bookmark when the paragraph is edited', async () => {
		const loaded = await load(
			`<w:p>${start(0, 'WholePara')}${run('First paragraph')}</w:p>${end(0)}<w:p>${run('Second')}</w:p>`,
		);
		const [first, second] = loaded.model.blocks.map(expectParagraph);
		const next = edited(first!, 'The first paragraph', [
			anchor('WholePara', 'start', 0),
			{ ...anchor('WholePara', 'end', 19), block: true },
		]);
		const xml = await savedBody(loaded, { ...loaded.model, blocks: [next, second!] });
		expect(xml).toMatch(/<\/w:p><w:bookmarkEnd w:id="0"\/><w:p/);
		expectPairs(xml);
	});

	it('drops the block end of a whole-paragraph bookmark that was deleted', async () => {
		const loaded = await load(
			`<w:p>${start(0, 'WholePara')}${run('First paragraph')}</w:p>${end(0)}<w:p>${run('Second')}</w:p>`,
		);
		const [first, second] = loaded.model.blocks.map(expectParagraph);
		const xml = await savedBody(loaded, {
			...loaded.model,
			blocks: [edited(first!, 'First paragraph', []), second!],
		});
		expect(xml).not.toContain('bookmark');
	});

	it('gives no notice for body bookmarks, and one for bookmarks the editor moves by text diff', async () => {
		const loaded = await load(`<w:p>${start(1, 'bm')}${run('Body')}${end(1)}</w:p>`);
		expect(loaded.model.warnings.join(' ')).not.toMatch(/bookmark/i);
		const note: Paragraph = {
			type: 'paragraph',
			id: 'n',
			runs: [{ text: 'x' }],
			bookmarks: ['n1'],
		};
		const box: Paragraph = {
			type: 'paragraph',
			id: 'box',
			runs: [
				{
					text: '',
					image: { textBoxContent: { blocks: [note] } } as unknown as NonNullable<
						Paragraph['runs'][number]['image']
					>,
				},
			],
		};
		expect(
			storyBookmarkWarnings({
				...loaded.model,
				footnotes: [{ id: '1', blocks: [note] }],
			} as DocumentModel),
		).toEqual([]);
		expect(
			storyBookmarkWarnings({
				...loaded.model,
				footnotes: [{ id: '1', blocks: [box] }],
			} as DocumentModel),
		).toEqual([expect.stringMatching(/^Bookmarks in text boxes/)]);
		expect(storyBookmarkWarnings(loaded.model)).toEqual([]);
	});
});
