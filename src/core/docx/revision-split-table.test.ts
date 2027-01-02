// A table that one reviewer inserted into a paragraph: Word 16.0.20625 marks the break before it as
// inserted and lists it and the rows as one revision; rejecting that joins the paragraph again.
import { expect, it } from 'vitest';
import type { DocumentModel } from './model';
import {
	acceptRevision,
	linkedRevisionIds,
	rejectAllRevisions,
	rejectRevision,
} from './revision-commands';
import { loadDocx } from './parse';
import { docx } from './test-support/compare-docs';

const ins = (id: number, author = 'Ada') =>
	`<w:ins w:id="${id}" w:author="${author}" w:date="2026-01-01T00:00:00Z"/>`;
const row = (id: number, author?: string) =>
	`<w:tr><w:trPr>${ins(id, author)}</w:trPr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr>`;
const first = (rows: string) =>
	`<w:p><w:pPr><w:rPr>${ins(1)}</w:rPr></w:pPr><w:r><w:t>Hello</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
const divided = (rows: string) => docx(`${first(rows)}<w:p><w:r><w:t> world</w:t></w:r></w:p>`);
const open = async (rows: string) => (await loadDocx(await divided(rows))).model;
const shown = ({ blocks }: DocumentModel) =>
	blocks.map((block) =>
		block.type === 'table'
			? block.rows.length
			: 'runs' in block && block.runs.map(({ text }) => text).join(''),
	);

it.each(['1', '2', '3'])('resolves the break and the rows together from %s', async (id) => {
	const model = await open(row(2) + row(3));
	expect(linkedRevisionIds(model, id).sort()).toEqual(['1', '2', '3']);
	expect(shown(acceptRevision(model, id))).toEqual(['Hello', 2, ' world']);
	expect(shown(rejectRevision(model, id))).toEqual(['Hello world']);
});

it('rejects it with all revisions', async () => {
	expect(shown(rejectAllRevisions(await open(row(2) + row(3))))).toEqual(['Hello world']);
});

it('keeps rows of someone else, or that were there before, apart from the break', async () => {
	for (const rows of [row(2) + row(3, 'Bob'), row(2) + row(3).replace(/<w:trPr>.*?<\/w:trPr>/, '')])
		expect(linkedRevisionIds(await open(rows), '1')).toEqual(['1']);
});

it.each(['1', '2'])('does the same for a table nested in a cell, from %s', async (id) => {
	const { model } = await loadDocx(
		await docx(
			`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${first(row(2))}<w:p><w:r><w:t> world</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>`,
		),
	);
	const cellOf = ({ blocks }: DocumentModel) => {
		const cell = blocks[0]?.type === 'table' ? blocks[0].rows[0]![0]! : undefined;
		return [
			cell?.paragraphs.map(({ runs }) => runs.map(({ text }) => text).join('')),
			cell?.sourceBlocks?.filter(({ type }) => type === 'table').length,
		];
	};
	expect(cellOf(rejectRevision(model, id))).toEqual([['Hello world'], 0]);
	expect(cellOf(acceptRevision(model, id))).toEqual([['Hello', ' world'], 1]);
});

it('rejects the rows alone where no paragraph follows the table', async () => {
	const { model } = await loadDocx(await docx(`${first(row(2))}<w:sectPr/>`));
	expect(linkedRevisionIds(model, '2')).toEqual(['2']);
	expect(shown(rejectRevision(model, '2'))).toEqual(['Hello']);
});
