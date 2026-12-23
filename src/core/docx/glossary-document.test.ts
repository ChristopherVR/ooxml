import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
	copyGlossaryBlocks,
	glossaryBlocksCopy,
	glossaryBlocksWritable,
	glossaryEntryKey,
	createListDefinition,
	glossaryPreview,
	loadDocx,
	readGlossaryEntryContent,
} from './index';
import { createDocument, type Block, type Paragraph } from './model';
import { saveDocx } from './save';
import { anchorsCurrent, paragraphAnchors } from './text-anchors';
import { must } from './test-support/access';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

describe('glossary building blocks', () => {
	it('creates the glossary part for a saved selection and reads it back', async () => {
		const model = createDocument();
		model.glossary = [
			{
				name: 'Sign-off',
				gallery: 'docParts',
				category: 'General',
				description: 'Closing line',
				blocks: [
					{ type: 'paragraph', id: 'a', runs: [{ text: 'Kind regards,', bold: true }] },
					{ type: 'paragraph', id: 'b', runs: [{ text: 'The team' }] },
				],
			},
		];
		const bytes = await saveDocx(model);
		const zip = await JSZip.loadAsync(bytes);
		const xml = await must(zip.file('word/glossary/document.xml')).async('string');
		expect(xml).toContain('<w:gallery w:val="docParts"/>');
		expect(xml).toContain('w:val="Sign-off"');
		expect(await must(zip.file('[Content_Types].xml')).async('string')).toContain(
			'document.glossary+xml',
		);
		expect(await must(zip.file('word/_rels/document.xml.rels')).async('string')).toContain(
			'glossaryDocument',
		);
		const loaded = await loadDocx(bytes);
		const entry = must(loaded.model.glossary?.[0]);
		expect(entry).toMatchObject({
			name: 'Sign-off',
			gallery: 'docParts',
			description: 'Closing line',
		});
		expect(entry.blocks).toHaveLength(2);
		expect(glossaryPreview(entry)).toBe('Kind regards,');
		// An untouched glossary is not rewritten.
		const same = await JSZip.loadAsync(await loaded.save(loaded.model));
		expect(await must(same.file('word/glossary/document.xml')).async('string')).toBe(xml);
	});

	it('adds to and deletes from an existing glossary, keeping the other entries', async () => {
		const first = createDocument();
		first.glossary = ['One', 'Two'].map((name) => ({
			name,
			gallery: 'autoTxt',
			category: 'General',
			blocks: [{ type: 'paragraph' as const, id: name, runs: [{ text: name }] }],
		}));
		const loaded = await loadDocx(await saveDocx(first));
		const model = loaded.model;
		model.glossary = [
			...must(model.glossary).filter((entry) => entry.name !== 'One'),
			{
				name: 'Three',
				gallery: 'docParts',
				category: 'General',
				blocks: [{ type: 'paragraph', id: 'c', runs: [{ text: 'Three' }] }],
			},
		];
		const xml = await must(
			(await JSZip.loadAsync(await loaded.save(model))).file('word/glossary/document.xml'),
		).async('string');
		expect(xml).not.toContain('w:val="One"');
		expect(xml).toContain('w:val="Two"');
		expect(xml).toContain('w:val="Three"');
		expect(glossaryEntryKey({ name: 'a', gallery: 'g', category: 'c' })).toContain('a');
	});

	it('writes the list of a saved selection beside it, and reads it back', async () => {
		const made = createListDefinition(undefined, [
			{ level: 0, start: 3, numFmt: 'upperRoman', lvlText: '%1.' },
		]);
		const first = createDocument();
		first.numberingCatalog = made.catalog;
		const item = (id: string, numId: number): Paragraph => ({
			type: 'paragraph',
			id,
			runs: [{ text: id }],
			numbering: { numId, level: 0 },
		});
		const listed = (name: string, numId: number) => ({
			name,
			gallery: 'docParts',
			category: 'General',
			blocks: [item('a', numId), item('b', numId)],
		});
		// The document has no list 99.
		first.glossary = [listed('One', made.numId), listed('Two', made.numId), listed('Lost', 99)];
		const bytes = await saveDocx(first);
		const zip = await JSZip.loadAsync(bytes);
		expect(await must(zip.file('word/glossary/_rels/document.xml.rels')).async('string')).toContain(
			'Target="numbering.xml"',
		);
		expect(await must(zip.file('[Content_Types].xml')).async('string')).toContain(
			'/word/glossary/numbering.xml',
		);
		const { model } = await loadDocx(bytes);
		const place = async (index: number) => {
			const content = must(await readGlossaryEntryContent(model, must(model.glossary?.[index])));
			const added: unknown[] = [];
			const placed = content.place({
				prefix: 'x',
				newPartName: () => '',
				newList: (levels) => 70 + added.push(levels),
			});
			return { added, placed };
		};
		const { added, placed } = await place(0);
		expect(added).toMatchObject([[{ level: 0, start: 3, numFmt: 'upperRoman', lvlText: '%1.' }]]);
		expect(placed).toMatchObject({
			partial: false,
			blocks: [{ numbering: { numId: 71 } }, { numbering: { numId: 71 } }],
		});
		const numIds = must(model.glossary).map(
			({ blocks }) => (blocks[0] as Paragraph).numbering?.numId,
		);
		expect(new Set(numIds.slice(0, 2)).size).toBe(2);
		expect(numIds[2]).toBeUndefined();

		// A second list joins the part and leaves the definitions there as they are.
		const again = await loadDocx(bytes);
		again.model.glossary = [...must(again.model.glossary), listed('Three', made.numId)];
		const later = await JSZip.loadAsync(await again.save(again.model));
		const numbering = await must(later.file('word/glossary/numbering.xml')).async('string');
		expect(numbering.match(/<w:num /g)).toHaveLength(3);
	});

	it('replaces the entry of the same name, gallery and category when a selection is saved', async () => {
		const first = createDocument();
		first.glossary = [
			{
				name: 'Note',
				gallery: 'autoTxt',
				category: 'General',
				blocks: [{ type: 'paragraph', id: 'a', runs: [{ text: 'Old text' }] }],
			},
		];
		const loaded = await loadDocx(await saveDocx(first));
		loaded.model.glossary = [
			{
				name: 'Note',
				gallery: 'autoTxt',
				category: 'General',
				blocks: [{ type: 'paragraph', id: 'b', runs: [{ text: 'New text' }] }],
			},
		];
		const bytes = await loaded.save(loaded.model);
		const xml = await must((await JSZip.loadAsync(bytes)).file('word/glossary/document.xml')).async(
			'string',
		);
		expect(xml.match(/w:val="Note"/g)).toHaveLength(1);
		expect(xml).toContain('New text');
		expect(xml).not.toContain('Old text');
		const entries = must((await loadDocx(bytes)).model.glossary);
		expect(entries.map(glossaryPreview)).toEqual(['New text']);
	});

	it('copies an entry under new ids, without the notes and comments of its own parts', () => {
		const text = (id: string) => ({
			type: 'paragraph' as const,
			id,
			runs: [
				{ text: id, commentIds: ['0'] },
				{ text: '', noteReference: { kind: 'footnote' as const, id: '1' } },
			],
		});
		const inner = { type: 'table' as const, id: 'inner', rows: [[{ paragraphs: [text('b')] }]] };
		const blocks = [
			text('a'),
			{
				type: 'table' as const,
				id: 'outer',
				rows: [[{ paragraphs: [text('c')], sourceBlocks: [inner, text('c')] }]],
			},
		];
		const before = structuredClone(blocks);
		const json = JSON.stringify(glossaryBlocksCopy(blocks, 'new'));
		expect(json).not.toMatch(/commentIds|noteReference/);
		const ids = [...json.matchAll(/"id":"([^"]*)"/g)].map((match) => match[1]!);
		expect(ids.every((id) => id.startsWith('new'))).toBe(true);
		// `c` is in the cell's paragraphs and in its blocks, as one paragraph.
		expect(new Set(ids).size).toBe(5);
		expect(blocks).toEqual(before);
	});

	it('copies nothing that names another place: lists, people, links by id, bookmarks in use', () => {
		const field = { instr: ' PAGE ', simple: true };
		const runs = [
			{ text: '1', field, fieldInstanceId: 'gl0:f' },
			{ text: 'link', link: { relationshipId: 'rId1', anchor: 'there' } },
		];
		const source: Paragraph = {
			type: 'paragraph',
			id: 'a',
			runs,
			numbering: { numId: 3, level: 0 },
			permissions: [{ id: '1', group: 'everyone', from: 0, to: 1 }],
			bookmarks: ['Taken', 'Free'],
			bookmarkAnchors: paragraphAnchors(runs, [
				{ name: 'Taken', edge: 'start', offset: 0 },
				{ name: 'Free', edge: 'start', offset: 1 },
				{ name: 'Free', edge: 'end', offset: 5 },
			]),
		};
		const usedBookmarks = new Set(['taken']);
		const { blocks, partial } = copyGlossaryBlocks([source], 'x', { usedBookmarks });
		const copy = blocks[0] as Paragraph;
		expect(partial).toBe(true);
		expect(copy).not.toHaveProperty('permissions');
		expect(copy).not.toHaveProperty('numbering');
		expect(copy.bookmarks).toEqual(['Free']);
		expect(copy.bookmarkAnchors!.anchors.map(({ name }) => name)).toEqual(['Free', 'Free']);
		expect(anchorsCurrent(copy.runs, copy.bookmarkAnchors)).toBe(true);
		expect(copy.runs[1]!.link).toEqual({ anchor: 'there' });
		const [again] = glossaryBlocksCopy([source], 'y') as Paragraph[];
		expect(again!.runs[0]!.fieldInstanceId).not.toBe(copy.runs[0]!.fieldInstanceId);
		const kept = copyGlossaryBlocks([source], 'z', { keepLists: true });
		expect(kept).toMatchObject({ partial: false, blocks: [{ numbering: { numId: 3 } }] });
		const gone = copyGlossaryBlocks([source], 'g', { keepLists: (numId) => numId !== 3 });
		expect(gone.partial).toBe(true);
		expect(gone.blocks[0]).not.toHaveProperty('numbering');
		expect(copyGlossaryBlocks([source], 't', { asText: true }).partial).toBe(false);
	});

	it('gives two copies of a field without an identity two', () => {
		const field = { instr: ' PAGE ', simple: true };
		const source = [{ type: 'paragraph' as const, id: 'a', runs: [{ text: '1', field }] }];
		const [one, two] = ['x', 'y'].map((prefix) => glossaryBlocksCopy(source, prefix)[0]);
		const idOf = (block: Block | undefined) => (block as Paragraph).runs[0]!.fieldInstanceId;
		expect(idOf(one)).toBeDefined();
		expect(idOf(one)).not.toBe(idOf(two));
	});

	it('keeps a glossary that Word wrote untouched and lists its entries', async () => {
		const zip = await JSZip.loadAsync(await saveDocx(createDocument()));
		const glossary = `<w:glossaryDocument xmlns:w="${W}"><w:docParts><w:docPart><w:docPartPr><w:name w:val="Footer note"/><w:category><w:name w:val="General"/><w:gallery w:val="placeholder"/></w:category></w:docPartPr><w:docPartBody><w:p><w:r><w:t>Footer text</w:t></w:r></w:p></w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>`;
		zip.file('word/glossary/document.xml', glossary);
		zip.file(
			'word/_rels/document.xml.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/glossaryDocument" Target="glossary/document.xml"/></Relationships>`,
		);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		expect(glossaryPreview(must(loaded.model.glossary?.[0]))).toBe('Footer text');
		const saved = await JSZip.loadAsync(await loaded.save(loaded.model));
		expect(await must(saved.file('word/glossary/document.xml')).async('string')).toBe(glossary);
		expect(glossaryBlocksWritable(must(loaded.model.glossary?.[0]).blocks)).toBe(true);
	});
});
