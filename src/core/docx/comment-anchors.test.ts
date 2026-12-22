// Comment anchors are kept where they are, at character precision, through load, edit and save.
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { Block, DocumentModel, Paragraph, Table, TextRun } from './model';
import { loadDocx } from './parse';
import { deleteRow } from './table-structure';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const start = (id: number) => `<w:commentRangeStart w:id="${id}"/>`;
const end = (id: number) =>
	`<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
const table = (cell: string) =>
	`<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p>${cell}</w:p></w:tc></w:tr></w:tbl>`;

async function docx(body: string): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document ${NS} ${R}><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/comments.xml',
		`<w:comments ${NS}>${[0, 1]
			.map(
				(id) => `<w:comment w:id="${id}" w:author="A"><w:p>${run(`note ${id}`)}</w:p></w:comment>`,
			)
			.join('')}</w:comments>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}
const fixture = (name: string) =>
	new Uint8Array(readFileSync(new URL(`./__fixtures__/${name}.docx`, import.meta.url)));

async function bodyXml(bytes: Uint8Array): Promise<string> {
	const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
	return xml
		.replace(/^[\s\S]*?<w:body>/, '')
		.replace(/<w:sectPr[\s\S]*$/, '')
		.replace(/ w:rsid\w*="[^"]*"| w14:\w+="[^"]*"/g, '')
		.replace(/<w:(rPr|pPr|tblPr|tblGrid|tcPr|tblPrEx)>[\s\S]*?<\/w:\1>/g, '')
		.replace(/ xml:space="preserve"/g, '');
}

/** Each paragraph's runs as `text[ids]`, through tables. */
function shape(blocks: Block[]): string[] {
	return blocks.flatMap((block) =>
		block.type === 'paragraph'
			? [block.runs.map((r) => `${r.text}${r.commentIds ? `[${r.commentIds}]` : ''}`).join('|')]
			: block.rows.flatMap((row) => row.flatMap((cell) => shape(cell.paragraphs))),
	);
}

/** Rewrites every paragraph's text runs (not points) with `edit`. */
function editText(model: DocumentModel, edit: (run: TextRun) => TextRun): DocumentModel {
	const paragraph = (block: Paragraph): Paragraph => ({
		...block,
		runs: block.runs.map((item) => (item.text ? edit(item) : item)),
	});
	return {
		...model,
		blocks: model.blocks.map((block) =>
			block.type === 'paragraph'
				? paragraph(block)
				: {
						...block,
						rows: block.rows.map((row) =>
							row.map((cell) => ({ ...cell, paragraphs: cell.paragraphs.map(paragraph) })),
						),
					},
		),
	};
}
const upper = (model: DocumentModel) =>
	editText(model, (item) => ({ ...item, text: item.text.toUpperCase() }));

describe('comment anchors at character precision', () => {
	it('keeps a collapsed comment as a point and writes it back where it was', async () => {
		const loaded = await loadDocx(
			await docx(`<w:p>${run('Hello ')}${start(0)}${end(0)}${run('world')}</w:p>`),
		);
		expect(shape(loaded.model.blocks)).toEqual(['Hello |[0]|world']);
		expect(await bodyXml(await loaded.save(upper(loaded.model)))).toBe(
			`<w:p>${run('HELLO ')}${start(0)}${end(0)}${run('WORLD')}</w:p>`.replace(
				/ xml:space="preserve"/g,
				'',
			),
		);
	});

	it('edits a paragraph whose comment reference run holds a cached page break', async () => {
		// Word leaves its pagination cache in whichever run starts a page, the reference's too.
		const reference = '<w:r><w:lastRenderedPageBreak/><w:commentReference w:id="0"/></w:r>';
		const loaded = await loadDocx(
			await docx(`<w:p>${start(0)}${run('Hello')}<w:commentRangeEnd w:id="0"/>${reference}</w:p>`),
		);
		expect(shape(loaded.model.blocks)).toEqual(['Hello[0]']);
		const xml = await bodyXml(await loaded.save(upper(loaded.model)));
		expect(xml).toBe(
			`<w:p>${start(0)}${run('HELLO')}<w:commentRangeEnd w:id="0"/>${reference}</w:p>`.replace(
				/ xml:space="preserve"/g,
				'',
			),
		);
	});

	it('edits a paragraph holding a comment mark pasted with comment text (Institut Pasteur)', async () => {
		// Word shows nothing for a `w:annotationRef` outside a comment; it stays where it was. Its run
		// properties go, as a carried `w:commentReference` run's already do on main.
		const mark = '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>';
		const loaded = await loadDocx(
			await docx(`<w:p>${run('entity in ')}${mark}${run('question')}</w:p>`),
		);
		expect(shape(loaded.model.blocks)).toEqual(['entity in |question']);
		const xml = await bodyXml(await loaded.save(upper(loaded.model)));
		expect(xml).toBe(
			`<w:p>${run('ENTITY IN ')}<w:r><w:annotationRef/></w:r>${run('QUESTION')}</w:p>`.replace(
				/ xml:space="preserve"/g,
				'',
			),
		);
	});

	it('keeps a comment in an empty paragraph when text is typed into it', async () => {
		const loaded = await loadDocx(await docx(`<w:p>${start(0)}${end(0)}</w:p>`));
		expect(shape(loaded.model.blocks)).toEqual(['[0]']);
		const paragraph = loaded.model.blocks[0] as Paragraph;
		const typed = {
			...loaded.model,
			blocks: [{ ...paragraph, runs: [...paragraph.runs, { text: 'Typed' }] }],
		};
		expect(await bodyXml(await loaded.save(typed))).toBe(
			`<w:p>${start(0)}${end(0)}<w:r><w:t>Typed</w:t></w:r></w:p>`,
		);
	});

	it('writes one start for a range opened in an empty paragraph', async () => {
		const loaded = await loadDocx(
			await docx(`<w:p>${start(0)}</w:p><w:p>${run('Two')}${end(0)}</w:p>`),
		);
		expect(shape(loaded.model.blocks)).toEqual(['[0]', 'Two[0]']);
		const xml = await bodyXml(await loaded.save(upper(loaded.model)));
		expect(xml).toBe(`<w:p>${start(0)}</w:p><w:p><w:r><w:t>TWO</w:t></w:r>${end(0)}</w:p>`);
	});

	it('keeps a range that takes in the paragraph mark ending at the next paragraph', async () => {
		const loaded = await loadDocx(
			await docx(`<w:p>${start(0)}${run('Whole')}</w:p><w:p>${end(0)}${run('Next')}</w:p>`),
		);
		expect(shape(loaded.model.blocks)).toEqual(['Whole[0]', '[0]|Next']);
		expect(await bodyXml(await loaded.save(upper(loaded.model)))).toBe(
			`<w:p>${start(0)}<w:r><w:t>WHOLE</w:t></w:r></w:p><w:p>${end(0)}<w:r><w:t>NEXT</w:t></w:r></w:p>`,
		);
	});

	it('keeps a range around a table whose edges sit beside the paragraphs text', async () => {
		const loaded = await loadDocx(
			await docx(
				`<w:p>${run('Before')}${start(0)}</w:p>${table(run('cell'))}<w:p>${end(0)}${run('After')}</w:p>`,
			),
		);
		expect(shape(loaded.model.blocks)).toEqual(['Before|[0]', 'cell[0]', '[0]|After']);
		const xml = await bodyXml(await loaded.save(upper(loaded.model)));
		expect(xml).toContain(`<w:p><w:r><w:t>BEFORE</w:t></w:r>${start(0)}</w:p>`);
		expect(xml).toContain(`<w:p>${end(0)}<w:r><w:t>AFTER</w:t></w:r></w:p>`);
		expect(xml.match(/commentRangeStart/g)).toHaveLength(1);
	});

	it('closes a whole-table comment after the table, as Word saves it', async () => {
		const bytes = fixture('word-comment-whole-table');
		const loaded = await loadDocx(bytes);
		// The range ends between blocks: the paragraph after the table is not commented.
		expect(shape(loaded.model.blocks)).toEqual(['Before', 'A1[0]', '', '', 'B2[0]', 'After']);
		expect(await loaded.save()).toEqual(bytes);
		const xml = await bodyXml(await loaded.save(upper(loaded.model)));
		expect(xml.match(/<w:commentRangeStart /g)).toHaveLength(1);
		expect(xml.match(/<w:commentRangeEnd /g)).toHaveLength(1);
		expect(xml).toContain(`<w:p>${start(0)}<w:r><w:t>A1</w:t></w:r></w:p>`);
		expect(xml).toContain(
			`</w:tbl><w:commentRangeEnd w:id="0"/><w:p><w:r><w:commentReference w:id="0"/></w:r><w:r><w:t>AFTER</w:t></w:r></w:p>`,
		);
	});

	it('edits a paragraph whose comment anchors sit inside a hyperlink', async () => {
		const loaded = await loadDocx(
			await docx(
				`<w:p><w:hyperlink w:anchor="x">${run('see ')}${start(0)}${run('link')}${end(0)}</w:hyperlink>${run(' tail')}</w:p>`,
			),
		);
		expect(shape(loaded.model.blocks)).toEqual(['see |link[0]| tail']);
		expect(await bodyXml(await loaded.save(upper(loaded.model)))).toBe(
			`<w:p><w:hyperlink w:anchor="x"><w:r><w:t>SEE </w:t></w:r>${start(0)}<w:r><w:t>LINK</w:t></w:r>${end(0)}</w:hyperlink><w:r><w:t> TAIL</w:t></w:r></w:p>`,
		);
	});

	it('keeps text typed at either edge outside the range, and text typed inside in it', async () => {
		const loaded = await loadDocx(
			await docx(`<w:p>${run('aaa ')}${start(0)}${run('bbb')}${end(0)}${run(' ccc')}</w:p>`),
		);
		const [before, commented, after] = (loaded.model.blocks[0] as Paragraph).runs as [
			TextRun,
			TextRun,
			TextRun,
		];
		// Typed at the edges (the editor does not carry the comment onto it) and inside.
		const edited = {
			...loaded.model,
			blocks: [
				{
					...(loaded.model.blocks[0] as Paragraph),
					runs: [
						{ ...before, text: 'aaa X' },
						{ ...commented, text: 'bYbb' },
						{ ...after, text: 'Z ccc' },
					],
				},
			],
		};
		expect(await bodyXml(await loaded.save(edited))).toBe(
			`<w:p><w:r><w:t>aaa X</w:t></w:r>${start(0)}<w:r><w:t>bYbb</w:t></w:r>${end(0)}<w:r><w:t>Z ccc</w:t></w:r></w:p>`,
		);
	});

	it('keeps anchors in their source order beside bookmarks when the paragraph is edited', async () => {
		const loaded = await loadDocx(
			await docx(
				`<w:p>${run('one ')}<w:bookmarkStart w:id="5" w:name="mark"/>${start(0)}${start(1)}${run('two')}<w:commentRangeEnd w:id="0"/><w:bookmarkEnd w:id="5"/><w:r><w:commentReference w:id="0"/></w:r>${end(1)}${run(' three')}</w:p>`,
			),
		);
		const xml = await bodyXml(
			await loaded.save(
				editText(loaded.model, (item) =>
					item.commentIds ? item : { ...item, text: item.text.toUpperCase() },
				),
			),
		);
		expect(xml).toBe(
			`<w:p><w:r><w:t>ONE </w:t></w:r><w:bookmarkStart w:id="5" w:name="mark"/>${start(0)}${start(1)}<w:r><w:t>two</w:t></w:r><w:commentRangeEnd w:id="0"/><w:bookmarkEnd w:id="5"/><w:r><w:commentReference w:id="0"/></w:r>${end(1)}<w:r><w:t> THREE</w:t></w:r></w:p>`,
		);
	});

	it('round-trips overlapping comments and replies Word saved, and keeps them through edits', async () => {
		const bytes = fixture('word-comment-overlap-replies');
		const loaded = await loadDocx(bytes);
		expect(loaded.model.comments?.find((comment) => comment.parentId)).toMatchObject({
			parentId: '0',
		});
		expect(shape(loaded.model.blocks)).toEqual([
			'alpha [0,1]|beta[0,1,2]| [0,1]|gamma[0,1,3]| delta[3]',
			'epsilon[3]| zeta eta',
		]);
		expect(await loaded.save()).toEqual(bytes);
		const source = await bodyXml(bytes);
		// Uncommented text changes; every anchor stays as Word wrote it.
		const edited = editText(loaded.model, (item) =>
			item.commentIds ? item : { ...item, text: item.text.toUpperCase() },
		);
		expect(await bodyXml(await loaded.save(edited))).toBe(
			source.replace('<w:t> zeta eta<', '<w:t> ZETA ETA<'),
		);
	});

	it("keeps Word's order of anchors at one place when commented text grows", async () => {
		const loaded = await loadDocx(fixture('word-comment-overlap-replies'));
		// "gamma" ends comments 0 and 1, in that order; text typed inside it grows both ranges.
		const edited = editText(loaded.model, (item) =>
			item.text === 'gamma' ? { ...item, text: 'gamma rays' } : item,
		);
		expect(await bodyXml(await loaded.save(edited))).toContain(
			`<w:t>gamma rays</w:t></w:r>${end(0)}${end(1)}<w:r><w:t> delta</w:t>`,
		);
	});

	it('keeps anchors inside the tracked change, field or control they were read in', async () => {
		const ins = `<w:ins w:id="9" w:author="X">`;
		const loaded = await loadDocx(
			await docx(
				`<w:p>${run('a ')}${ins}${start(0)}${run('ins')}${end(0)}</w:ins><w:fldSimple w:instr=" AUTHOR ">${start(1)}${run('name')}${end(1)}</w:fldSimple></w:p>`,
			),
		);
		const xml = await bodyXml(await loaded.save(upper(loaded.model)));
		expect(xml).toContain(`${ins}${start(0)}<w:r><w:t>INS</w:t></w:r>${end(0)}</w:ins>`);
		expect(xml).toContain(
			`<w:fldSimple w:instr=" AUTHOR ">${start(1)}<w:r><w:t>NAME</w:t></w:r>${end(1)}</w:fldSimple>`,
		);
	});

	it('keeps a range around a field Word saved, through an edit of its result', async () => {
		const bytes = fixture('word-comment-field-link');
		const loaded = await loadDocx(bytes);
		expect(await loaded.save(loaded.model)).toEqual(bytes);
		const xml = await bodyXml(await loaded.save(upper(loaded.model)));
		expect(xml).toContain(`${start(0)}<w:r><w:t>SEE</w:t></w:r>${end(0)}`);
		expect(xml).toMatch(
			new RegExp(
				`${start(1)}<w:r><w:fldChar w:fldCharType="begin"/>[^]*<w:t>SITE</w:t>[^]*<w:fldChar w:fldCharType="end"/></w:r>${end(1)}`,
			),
		);
	});

	it('reads and keeps comment edges written between the cells and rows of a table', async () => {
		const cell = (text: string, around = '') => `<w:tc>${around}<w:p>${run(text)}</w:p></w:tc>`;
		const row = (...content: string[]) => `<w:tr>${content.join('')}</w:tr>`;
		const body =
			'<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
			row(cell('a'), start(0), cell('b')) +
			row(cell('c'), cell('d', start(1))) +
			'<w:commentRangeEnd w:id="0"/>' +
			row(cell('e'), cell('f')) +
			`</w:tbl><w:p>${run('after')}${end(1)}<w:r><w:commentReference w:id="0"/></w:r></w:p>`;
		const loaded = await loadDocx(await docx(body));
		const read = ['a', 'b[0]', 'c[0]', 'd[0,1]', 'e[1]', 'f[1]', 'after[1]'];
		expect(shape(loaded.model.blocks)).toEqual(read);
		const saved = await loaded.save(upper(loaded.model));
		expect(await bodyXml(saved)).toBe(
			(await bodyXml(await docx(body))).replace(
				/<w:t>(\w+)<\/w:t>/g,
				(_, text: string) => `<w:t>${text.toUpperCase()}</w:t>`,
			),
		);
		// Deleting the middle row keeps the second comment on the text after it.
		const block = loaded.model.blocks[0] as Table;
		const without = deleteRow(block, 1)!;
		const shorter = await loaded.save({
			...loaded.model,
			blocks: [without, ...loaded.model.blocks.slice(1)],
		});
		expect(shape((await loadDocx(shorter)).model.blocks)).toEqual([
			'a',
			'b[0]',
			'e[1]',
			'f[1]',
			'after[1]',
		]);
	});

	it('moves a comment edge past the table when its last or first row is deleted', async () => {
		const row = (text: string, before = '') =>
			`<w:tr>${before}<w:tc><w:p>${run(text)}</w:p></w:tc></w:tr>`;
		const grid = '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>';
		const without = async (body: string, block: number, index: number) => {
			const loaded = await loadDocx(await docx(body));
			const blocks = [...loaded.model.blocks];
			blocks[block] = deleteRow(blocks[block] as Table, index)!;
			return shape((await loadDocx(await loaded.save({ ...loaded.model, blocks }))).model.blocks);
		};
		const last = `${grid}${row('a')}${row('b', start(0))}</w:tbl><w:p>${run('after')}${end(0)}</w:p>`;
		expect(await without(last, 0, 1)).toEqual(['a', 'after[0]']);
		const first =
			`<w:p>${start(0)}${run('before')}</w:p>${grid}` +
			`${row('a', '<w:commentRangeEnd w:id="0"/>').replace('</w:p>', '<w:r><w:commentReference w:id="0"/></w:r></w:p>')}` +
			`${row('b')}</w:tbl>`;
		expect(await without(first, 1, 0)).toEqual(['before[0]', 'b']);
	});

	it('keeps a comment that held only the deleted row off the text around it', async () => {
		const cell = (text: string) => `<w:tc><w:p>${run(text)}</w:p></w:tc>`;
		const reference = '<w:r><w:commentReference w:id="0"/></w:r>';
		const loaded = await loadDocx(
			await docx(
				`<w:p>${run('before')}</w:p>${start(0)}<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
					`<w:tr>${cell('a')}<w:commentRangeEnd w:id="0"/><w:tc><w:p>${run('b')}${reference}</w:p></w:tc></w:tr>` +
					`<w:tr>${cell('c')}${cell('d')}</w:tr></w:tbl><w:p>${run('after')}</w:p>`,
			),
		);
		const blocks = [...loaded.model.blocks];
		blocks[1] = deleteRow(blocks[1] as Table, 0)!;
		const saved = await loaded.save({ ...loaded.model, blocks });
		const xml = await bodyXml(saved);
		expect(xml.indexOf('<w:commentRangeStart')).toBeLessThan(xml.indexOf('<w:commentRangeEnd'));
		expect(xml.indexOf('<w:commentRangeEnd')).toBeLessThan(xml.indexOf('<w:commentReference'));
		expect(shape((await loadDocx(saved)).model.blocks)).toEqual(['before', 'c', 'd', 'after']);
	});
});
