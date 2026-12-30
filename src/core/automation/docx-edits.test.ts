import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { createDocument, type Paragraph } from '../docx/model';
import { loadDocx } from '../docx/parse';
import { listRevisions, rejectAllRevisions } from '../docx/revision-commands';
import { saveDocx } from '../docx/save';
import { WORD_NS } from '../docx/xml';
import { applyDocxEdits, type DocxEdit } from './docx-edits';
import { acceptDocxRevisions, setDocxTrackChanges } from './docx-revisions';

const SECTION = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>';
const STYLES = `<w:styles xmlns:w="${WORD_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="berschrift1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/></w:style></w:styles>`;

async function docx(body: string) {
	const zip = await JSZip.loadAsync(await saveDocx(createDocument()));
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${body}${SECTION}</w:body></w:document>`,
	);
	zip.file('word/styles.xml', STYLES);
	return zip.generateAsync({ type: 'uint8array' });
}
const p = (text: string, pPr = '', rPr = '') =>
	`<w:p>${pPr && `<w:pPr>${pPr}</w:pPr>`}<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t>${text}</w:t></w:r></w:p>`;

/** p0 a heading, p1 body text in two runs, p2 centered, then a table (one cell), then p3. */
const BODY = [
	p('Title', '<w:pStyle w:val="berschrift1"/>'),
	'<w:p><w:r><w:t xml:space="preserve">First </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r></w:p>',
	p('Centered', '<w:jc w:val="center"/>', '<w:i/><w:sz w:val="30"/>'),
	`<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${p('Cell')}</w:tc></w:tr></w:tbl>`,
	p('Last', '<w:jc w:val="right"/>'),
].join('');

/** What a reader sees: each paragraph's style, alignment, list and formatted text. */
const view = (paragraphs: readonly Paragraph[]) =>
	paragraphs.map((paragraph) => {
		const runs: string[] = [];
		for (const run of paragraph.runs) {
			if (!run.text) continue;
			const marks = `${run.bold ? 'b' : ''}${run.italic ? 'i' : ''}${run.underline ? 'u' : ''}`;
			runs.push(`${marks && `${marks}:`}${run.text}`);
		}
		return [
			paragraph.style === 'Normal' ? '' : (paragraph.style ?? ''),
			paragraph.align ?? '',
			paragraph.numbering ? `list${paragraph.numbering.level}` : '',
			runs.join('|'),
		]
			.filter(Boolean)
			.join(' ');
	});
async function read(bytes: Uint8Array) {
	const { model } = await loadDocx(bytes);
	return view(
		model.blocks.flatMap((block) =>
			block.type === 'paragraph'
				? [block]
				: block.rows.flatMap((row) => row.flatMap((cell) => cell.paragraphs)),
		),
	);
}
async function rejected(bytes: Uint8Array) {
	const loaded = await loadDocx(bytes);
	return loaded.save(rejectAllRevisions(loaded.model));
}
const track = { author: 'Assistant', date: '2026-01-01T00:00:00Z' };

/** Applies directly, and checks that the tracked form accepts to that and rejects to the original. */
async function both(input: Uint8Array, edits: DocxEdit[]) {
	const direct = await read((await applyDocxEdits(input, edits)).bytes);
	const tracked = (await applyDocxEdits(input, edits, { track })).bytes;
	const accepted = await acceptDocxRevisions(tracked);
	expect(accepted.remaining).toBe(0);
	expect(await read(accepted.bytes)).toEqual(direct);
	expect(await read(await rejected(tracked))).toEqual(await read(input));
	expect(listRevisions((await loadDocx(tracked)).model).length).toBeGreaterThan(0);
	return direct;
}

const UNCHANGED = ['berschrift1 Title', 'First |b:bold', 'center i:Centered', 'Cell', 'right Last'];

describe('a batch of Word edits', () => {
	it('inserts headings, text and lists after a paragraph, in order', async () => {
		const result = await both(await docx(BODY), [
			{
				op: 'insertParagraphs',
				paragraphId: 'p1',
				paragraphs: [
					{ text: 'Risks', heading: 1 },
					{ text: 'Two of them:' },
					{ text: 'Cost', list: 'bullet' },
					{ text: 'Time', list: 'bullet' },
				],
			},
			{ op: 'insertParagraphs', paragraphId: 'p1', paragraphs: [{ text: 'Second insertion' }] },
			{
				op: 'insertParagraphs',
				paragraphId: 'p0',
				position: 'before',
				paragraphs: [{ text: 'Draft' }],
			},
		]);
		expect(result).toEqual([
			'Draft',
			'berschrift1 Title',
			'First |b:bold',
			'berschrift1 Risks',
			'Two of them:',
			'list0 Cost',
			'list0 Time',
			'Second insertion',
			...UNCHANGED.slice(2),
		]);
	});

	it('takes the look of the text beside it without its emphasis', async () => {
		const { bytes } = await applyDocxEdits(await docx(BODY), [
			{ op: 'insertParagraphs', paragraphId: 'p2', paragraphs: [{ text: 'More' }] },
		]);
		const added = (await loadDocx(bytes)).model.blocks[3] as Paragraph;
		expect(added).toMatchObject({ align: 'center', runs: [{ text: 'More', fontSize: 15 }] });
		expect(added.runs[0]!.italic).toBeUndefined();
	});

	it('installs a built-in heading style the document lacks', async () => {
		const result = await both(await docx(BODY), [
			{ op: 'insertParagraphs', paragraphId: 'p0', paragraphs: [{ text: 'Sub', heading: 2 }] },
		]);
		expect(result[1]).toBe('Heading2 Sub');
	});

	it('continues the list it stands in and leaves it for text', async () => {
		const start = (
			await applyDocxEdits(await docx(BODY), [
				{
					op: 'insertParagraphs',
					paragraphId: 'p1',
					paragraphs: [{ text: 'One', list: 'number' }],
				},
			])
		).bytes;
		const edits: DocxEdit[] = [
			{
				op: 'insertParagraphs',
				paragraphId: 'p2',
				paragraphs: [
					{ text: 'Two', list: 'number' },
					{ text: 'Dot', list: 'bullet' },
					{ text: 'Text' },
				],
			},
		];
		expect((await both(start, edits)).slice(2, 6)).toEqual([
			'list0 One',
			'list0 Two',
			'list0 Dot',
			'Text',
		]);
		const blocks = (await loadDocx((await applyDocxEdits(start, edits)).bytes)).model.blocks;
		const lists = blocks.slice(2, 5).map((block) => (block as Paragraph).numbering?.numId);
		expect(lists[1]).toBe(lists[0]);
		expect(lists[2]).not.toBe(lists[0]);
	});

	it('inserts at the end of the document and of a table cell', async () => {
		const input = await docx(BODY);
		const cell = (await loadDocx(input)).model.blocks[3];
		const cellId = cell?.type === 'table' ? cell.rows[0]![0]!.paragraphs[0]!.id : '';
		const last = (await loadDocx(input)).model.blocks.at(-1)!.id;
		const result = await both(input, [
			{
				op: 'insertParagraphs',
				paragraphId: last,
				paragraphs: [{ text: 'Appendix', heading: 1 }, { text: 'End' }],
			},
			{ op: 'insertParagraphs', paragraphId: cellId, paragraphs: [{ text: 'Second line' }] },
			{ op: 'insertParagraphs', paragraphId: last, paragraphs: [{ text: 'After', heading: 1 }] },
		]);
		expect(result).toEqual([
			...UNCHANGED.slice(0, 4),
			'Second line',
			'right Last',
			'berschrift1 Appendix',
			'right End',
			'berschrift1 After',
		]);
	});

	it('deletes paragraphs, the last one included, and replaces one', async () => {
		const input = await docx(BODY);
		const { blocks } = (await loadDocx(input)).model;
		expect(await both(input, [{ op: 'deleteParagraph', paragraphId: 'p1' }])).toEqual([
			UNCHANGED[0],
			...UNCHANGED.slice(2),
		]);
		const plain = await docx([p('A'), p('B', '<w:jc w:val="center"/>'), p('C'), p('D')].join(''));
		expect(
			await both(plain, [
				{ op: 'deleteParagraph', paragraphId: 'p3' },
				{ op: 'deleteParagraph', paragraphId: 'p2' },
			]),
		).toEqual(['A', 'center B']);
		const replace: DocxEdit[] = [
			{ op: 'insertParagraphs', paragraphId: 'p3', paragraphs: [{ text: 'New', heading: 1 }] },
			{ op: 'deleteParagraph', paragraphId: 'p3' },
		];
		expect(await both(plain, replace)).toEqual(['A', 'center B', 'C', 'berschrift1 New']);
		expect(
			await both(plain, [
				{ op: 'insertParagraphs', paragraphId: 'p2', paragraphs: [{ text: 'New' }] },
				{ op: 'deleteParagraph', paragraphId: 'p3' },
			]),
		).toEqual(['A', 'center B', 'C', 'New']);
		// Only the paragraph after the table could end the story.
		await expect(
			applyDocxEdits(input, [{ op: 'deleteParagraph', paragraphId: blocks.at(-1)!.id }]),
		).rejects.toThrow('Edit 1: This paragraph cannot be deleted: a story or cell must still end');
	});

	it('formats runs, alone or with new text', async () => {
		const result = await both(await docx(BODY), [
			{ op: 'formatRuns', paragraphId: 'p1', runIndex: 0, lastRunIndex: 1, set: { italic: true } },
			{ op: 'setRunText', paragraphId: 'p1', runIndex: 1, text: 'strong' },
			{ op: 'formatRuns', paragraphId: 'p2', runIndex: 0, set: { italic: null, underline: true } },
		]);
		expect(result.slice(1, 3)).toEqual(['i:First |bi:strong', 'center u:Centered']);
	});

	it('works beside a section end, around a table and on a paragraph holding a field', async () => {
		const input = await docx(
			[
				p('One', SECTION),
				'<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>7</w:t></w:r></w:fldSimple></w:p>',
				p('Before'),
				`<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${p('Cell')}</w:tc></w:tr></w:tbl>`,
				p('After'),
			].join(''),
		);
		const added = (paragraphId: string): DocxEdit => ({
			op: 'insertParagraphs',
			paragraphId,
			paragraphs: [{ text: `Added ${paragraphId}` }],
		});
		expect(await both(input, [added('p0'), added('p2')])).toEqual([
			'One',
			'Added p0',
			'Page |7',
			'Before',
			'Added p2',
			'Cell',
			'After',
		]);
		const field: DocxEdit[] = [{ op: 'deleteParagraph', paragraphId: 'p1' }];
		expect(await read((await applyDocxEdits(input, field)).bytes)).toHaveLength(4);
		await expect(applyDocxEdits(input, field, { track })).rejects.toThrow('it holds a field');
		await expect(
			applyDocxEdits(input, [{ op: 'deleteParagraph', paragraphId: 'p0' }], { track }),
		).rejects.toThrow('it ends a section');
	});

	it('deletes a paragraph with a link, a tab and a bookmark', async () => {
		const input = await docx(
			`${p('One')}<w:p><w:bookmarkStart w:id="4" w:name="Here"/><w:hyperlink w:anchor="Here"><w:r><w:t>Link</w:t></w:r></w:hyperlink><w:bookmarkEnd w:id="4"/><w:r><w:tab/><w:t>x</w:t></w:r></w:p>${p('Two')}`,
		);
		const edits: DocxEdit[] = [{ op: 'deleteParagraph', paragraphId: 'p1' }];
		expect(await both(input, edits)).toEqual(['One', 'Two']);
		// A link elsewhere to the bookmark still finds a place.
		const { model } = await loadDocx((await applyDocxEdits(input, edits)).bytes);
		expect((model.blocks[1] as Paragraph).bookmarks).toEqual(['Here']);
	});

	it('refuses edits that contradict each other, changing nothing', async () => {
		const input = await docx(BODY);
		const text: DocxEdit = { op: 'setRunText', paragraphId: 'p1', runIndex: 0, text: 'x' };
		await expect(applyDocxEdits(input, [text, text])).rejects.toThrow('Edit 2: An earlier edit');
		await expect(
			applyDocxEdits(input, [text, { op: 'deleteParagraph', paragraphId: 'p1' }]),
		).rejects.toThrow('Edit 2: Another edit changes text');
		await expect(
			applyDocxEdits(input, [{ op: 'deleteParagraph', paragraphId: 'nope' }]),
		).rejects.toThrow('does not exist');
		await expect(applyDocxEdits(input, [{ op: 'other' } as unknown as DocxEdit])).rejects.toThrow(
			'Unknown edit: other',
		);
	});

	it('writes a document tracking changes only as tracked changes', async () => {
		const { bytes } = await setDocxTrackChanges(await docx(BODY), true);
		const edits: DocxEdit[] = [
			{ op: 'insertParagraphs', paragraphId: 'p1', paragraphs: [{ text: 'New' }] },
		];
		await expect(applyDocxEdits(bytes, edits)).rejects.toThrow('Track Changes is on');
		const tracked = await applyDocxEdits(bytes, edits, { track });
		expect(listRevisions((await loadDocx(tracked.bytes)).model).map((r) => r.author)).toEqual([
			'Assistant',
			'Assistant',
		]);
		// Another edit there would tangle with the changes already waiting.
		await expect(
			applyDocxEdits(tracked.bytes, [{ op: 'deleteParagraph', paragraphId: 'p2' }], { track }),
		).rejects.toThrow('has tracked changes waiting');
	});
});
