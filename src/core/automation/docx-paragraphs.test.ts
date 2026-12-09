import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { createDocument, type Paragraph, type Table } from '../docx/model';
import { loadDocx } from '../docx/parse';
import { saveDocx } from '../docx/save';
import { WORD_NS } from '../docx/xml';
import {
	deleteDocxParagraph,
	deleteDocxParagraphs,
	insertDocxParagraph,
	splitDocxRun,
} from './docx-paragraphs';
import { findAutomationTool } from './tools/index';

const SECTION = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>';
const STYLES = `<w:styles xmlns:w="${WORD_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/></w:pPr></w:style></w:styles>`;

/** A document whose body is `body`, with a Normal style and a Heading 1 followed by Normal. */
async function docx(body: string) {
	const zip = await JSZip.loadAsync(await saveDocx(createDocument()));
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${body}${SECTION}</w:body></w:document>`,
	);
	zip.file('word/styles.xml', STYLES);
	return zip.generateAsync({ type: 'uint8array' });
}

const documentXml = async (bytes: Uint8Array) =>
	(await (await JSZip.loadAsync(bytes)).file('word/document.xml')?.async('string')) ?? '';

const blocks = async (bytes: Uint8Array) => (await loadDocx(bytes)).model.blocks;
const paragraph = async (bytes: Uint8Array, index: number) =>
	(await blocks(bytes))[index] as Paragraph;
const texts = async (bytes: Uint8Array) =>
	(await blocks(bytes)).map((block) =>
		block.type === 'paragraph'
			? block.runs.map((run) => run.text).join('')
			: block.rows.map((row) => row.map((cell) => cell.paragraphs.length)),
	);

const BODY = [
	'<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Title</w:t></w:r></w:p>',
	'<w:p><w:pPr><w:jc w:val="center"/><w:ind w:left="720"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t>Centered</w:t></w:r></w:p>',
	'<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
	`<w:p><w:pPr>${SECTION}</w:pPr><w:r><w:t>End of section one</w:t></w:r></w:p>`,
	'<w:p><w:r><w:t>Last</w:t></w:r></w:p>',
].join('');

describe('inserting a paragraph', () => {
	it('after a heading takes the following style, and the ids after it move', async () => {
		const input = await docx(BODY);
		const { bytes, id } = await insertDocxParagraph(input, {
			paragraphId: 'p0',
			position: 'after',
			text: 'Intro',
		});
		expect(id).toBe('p1');
		expect(await texts(bytes)).toEqual([
			'Title',
			'Intro',
			'Centered',
			[[1]],
			'End of section one',
			'Last',
		]);
		const intro = await paragraph(bytes, 1);
		expect(intro.style ?? 'Normal').toBe('Normal');
		expect(intro.runs[0]!.bold).toBeUndefined();
	});

	it("takes its neighbour's paragraph and character formatting, as Enter does", async () => {
		const input = await docx(BODY);
		const { bytes, id } = await insertDocxParagraph(input, {
			paragraphId: 'p1',
			position: 'after',
			text: 'More',
		});
		expect(id).toBe('p2');
		const more = await paragraph(bytes, 2);
		expect(more).toMatchObject({ align: 'center', indentLeftTwips: 720 });
		// Typed text continues the last run's formatting (italic), not the paragraph mark's (bold).
		expect(more.runs).toMatchObject([{ text: 'More', italic: true }]);
		expect(more.runs[0]!.bold).toBeUndefined();
		const before = await insertDocxParagraph(input, {
			paragraphId: 'p1',
			position: 'before',
			text: 'Heading',
			style: 'heading 1',
		});
		const heading = await paragraph(before.bytes, 1);
		expect(heading).toMatchObject({ style: 'Heading1', runs: [{ text: 'Heading' }] });
		expect(heading.align).toBeUndefined();
	});

	it('never copies a section break, and works in a table cell and an empty text', async () => {
		const input = await docx(BODY);
		const after = await insertDocxParagraph(input, { paragraphId: 'p3', position: 'after' });
		expect((await documentXml(after.bytes)).match(/<w:sectPr>/gu)).toHaveLength(2);
		expect(await texts(after.bytes)).toEqual([
			'Title',
			'Centered',
			[[1]],
			'End of section one',
			'',
			'Last',
		]);
		const table = (await blocks(input))[2] as Table;
		const cellId = table.rows[0]![0]!.paragraphs[0]!.id;
		const cell = await insertDocxParagraph(input, {
			paragraphId: cellId,
			position: 'after',
			text: 'Second line',
		});
		const reread = (await blocks(cell.bytes))[2] as Table;
		expect(reread.rows[0]![0]!.paragraphs.map((p) => p.runs[0]?.text)).toEqual([
			'Cell',
			'Second line',
		]);
		expect(cell.id).toBe(reread.rows[0]![0]!.paragraphs[1]!.id);
		await expect(
			insertDocxParagraph(input, { paragraphId: 'p0', position: 'after', style: 'Missing' }),
		).rejects.toThrow('No paragraph style');
	});
});

describe('deleting a paragraph', () => {
	it('deletes a paragraph and keeps the rest', async () => {
		const { bytes } = await deleteDocxParagraph(await docx(BODY), 'p1');
		expect(await texts(bytes)).toEqual(['Title', [[1]], 'End of section one', 'Last']);
	});

	it('refuses what would break the document', async () => {
		const input = await docx(BODY);
		await expect(deleteDocxParagraph(input, 'p3')).rejects.toThrow('ends a section');
		const table = (await blocks(input))[2] as Table;
		await expect(deleteDocxParagraph(input, table.rows[0]![0]!.paragraphs[0]!.id)).rejects.toThrow(
			'must still end with a paragraph',
		);
		const field = await docx(
			'<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p><w:p/>',
		);
		await expect(deleteDocxParagraph(field, 'p0')).rejects.toThrow('a field crosses its edge');
		const marked = await docx(
			'<w:p><w:bookmarkStart w:id="0" w:name="Start"/><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>',
		);
		await expect(deleteDocxParagraph(marked, 'p0')).rejects.toThrow('a bookmark crosses');
		await expect(deleteDocxParagraph(input, 'missing')).rejects.toThrow('does not exist');
	});
});

describe('deleting several paragraphs', () => {
	const TABLE = (text: string, marks = '') =>
		`<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p>${marks}<w:r><w:t>${text}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
	const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

	/** The text and bookmark markers of the body in order, an end named by its bookmark. */
	async function marks(bytes: Uint8Array) {
		const xml = await documentXml(bytes);
		const names = new Map(
			[...xml.matchAll(/<w:bookmarkStart w:id="(\d+)" w:name="(\w+)"\/>/gu)].map(([, id, name]) => [
				id,
				name,
			]),
		);
		return [
			...xml.matchAll(
				/<w:bookmarkStart w:id="\d+" w:name="(\w+)"\/>|<w:bookmarkEnd w:id="(\d+)"\/>|<w:t>(\w+)<\/w:t>/gu,
			),
		].map(([, start, end, text]) => text ?? (start ? `Start:${start}` : `End:${names.get(end!)}`));
	}

	it('deletes paragraphs and the tables between them, keeping the rest', async () => {
		const input = await docx(p('A') + p('B') + TABLE('Cell') + p('C') + p('D'));
		const { bytes, deleted, movedBookmarks } = await deleteDocxParagraphs(input, {
			paragraphId: 'p1',
			lastParagraphId: 'p3',
		});
		expect(deleted).toBe(3);
		expect(movedBookmarks).toEqual([]);
		expect(await texts(bytes)).toEqual(['A', 'D']);
	});

	it('moves the bookmarks of what it deletes to the next paragraph, or deletes them', async () => {
		const input = await docx(
			'<w:p><w:bookmarkStart w:id="0" w:name="Cut"/><w:r><w:t>One</w:t></w:r></w:p>' +
				'<w:p><w:r><w:t>Two</w:t></w:r><w:bookmarkEnd w:id="0"/><w:bookmarkStart w:id="1" w:name="Inside"/><w:r><w:t>Three</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>' +
				TABLE('Cell', '<w:bookmarkStart w:id="2" w:name="Cell"/>').replace(
					'</w:t></w:r>',
					'</w:t></w:r><w:bookmarkEnd w:id="2"/>',
				) +
				p('Four') +
				p('Five'),
		);
		// After Two and Three comes a table: the bookmarks go to the end of One.
		const kept = await deleteDocxParagraphs(input, { paragraphId: 'p1' });
		expect(kept.movedBookmarks).toEqual(['Cut', 'Inside']);
		expect(await marks(kept.bytes)).toEqual([
			'Start:Cut',
			'One',
			'End:Cut',
			'Start:Inside',
			'End:Inside',
			'Start:Cell',
			'Cell',
			'End:Cell',
			'Four',
			'Five',
		]);
		const span = await deleteDocxParagraphs(input, { paragraphId: 'p1', lastParagraphId: 'p3' });
		expect(span.movedBookmarks).toEqual(['Cut', 'Inside', 'Cell']);
		expect(await marks(span.bytes)).toEqual([
			'Start:Cut',
			'One',
			'End:Cut',
			'Start:Inside',
			'Start:Cell',
			'End:Inside',
			'End:Cell',
			'Five',
		]);
		await expect(
			deleteDocxParagraphs(input, { paragraphId: 'p1', keepBookmarks: false }),
		).rejects.toThrow('a bookmark crosses its edge');
		const gone = await deleteDocxParagraphs(input, {
			paragraphId: 'p0',
			lastParagraphId: 'p1',
			keepBookmarks: false,
		});
		expect(gone.movedBookmarks).toEqual([]);
		expect(await marks(gone.bytes)).toEqual(['Start:Cell', 'Cell', 'End:Cell', 'Four', 'Five']);
	});

	it('refuses what would break the document', async () => {
		const input = await docx(BODY);
		await expect(
			deleteDocxParagraphs(input, { paragraphId: 'p1', lastParagraphId: 'p3' }),
		).rejects.toThrow('one of them ends a section');
		await expect(
			deleteDocxParagraphs(input, { paragraphId: 'p1', lastParagraphId: 'p0' }),
		).rejects.toThrow('at or after it');
		const table = (await blocks(input))[2] as Table;
		await expect(
			deleteDocxParagraphs(input, {
				paragraphId: 'p1',
				lastParagraphId: table.rows[0]![0]!.paragraphs[0]!.id,
			}),
		).rejects.toThrow('same story or cell');
		await expect(
			deleteDocxParagraphs(input, { paragraphId: table.rows[0]![0]!.paragraphs[0]!.id }),
		).rejects.toThrow('must still end with a paragraph');
		const field = await docx(
			'<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p><w:p/>',
		);
		await expect(deleteDocxParagraphs(field, { paragraphId: 'p1' })).rejects.toThrow(
			'a field crosses its edge',
		);
		// Both paragraphs of the field go together.
		const both = await deleteDocxParagraphs(field, { paragraphId: 'p0', lastParagraphId: 'p1' });
		expect(await documentXml(both.bytes)).not.toContain('fldChar');
	});
});

describe('splitting a run', () => {
	it('splits a run in two that keep its formatting', async () => {
		const { bytes } = await splitDocxRun(await docx(BODY), {
			paragraphId: 'p1',
			runIndex: 0,
			offset: 3,
		});
		expect((await paragraph(bytes, 1)).runs).toMatchObject([
			{ text: 'Cen', italic: true },
			{ text: 'tered', italic: true },
		]);
		expect(await documentXml(bytes)).toContain(
			'<w:r><w:rPr><w:i/></w:rPr><w:t>Cen</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>tered</w:t></w:r>',
		);
	});

	it('refuses an offset at an edge and a run that is not ordinary text', async () => {
		const input = await docx(
			'<w:p><w:r><w:t>Text</w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>',
		);
		await expect(
			splitDocxRun(input, { paragraphId: 'p0', runIndex: 0, offset: 4 }),
		).rejects.toThrow('from 1 to 3');
		await expect(
			splitDocxRun(input, { paragraphId: 'p0', runIndex: 1, offset: 1 }),
		).rejects.toThrow('Only ordinary text runs');
	});
});

it('the paragraph tools run through the shared definitions', async () => {
	const input = await docx(BODY);
	const insert = findAutomationTool('docx_insert_paragraph');
	const remove = findAutomationTool('docx_delete_paragraph');
	const split = findAutomationTool('docx_split_run');
	if (insert?.kind !== 'edit' || remove?.kind !== 'edit' || split?.kind !== 'edit')
		throw new Error('expected edit tools');
	const added = (await insert.run(input, {
		paragraphId: 'p4',
		position: 'after',
		text: 'City',
	})) as { bytes: Uint8Array; id: string };
	expect(added.id).toBe('p5');
	const removed = await remove.run(added.bytes, { paragraphId: added.id });
	expect(await texts(removed.bytes!)).toEqual(await texts(input));
	const halves = await split.run(input, { paragraphId: 'p4', runIndex: 0, offset: 2 });
	expect((await paragraph(halves.bytes!, 4)).runs.map((run) => run.text)).toEqual(['La', 'st']);
	await expect(insert.run(input, { paragraphId: 'p0', position: 'inside' })).rejects.toThrow(
		'Invalid docx_insert_paragraph parameters',
	);
});
