// Combining a copy in which one reviewer moved a passage or changed a table's columns with one in
// which the other worked on the same content.
import { describe, expect, it } from 'vitest';
import type { DocumentModel, Table } from '../../model';
import { loadDocx } from '../../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../../revision-commands';
import { bodyText, docx } from '../../test-support/compare-docs';
import { combineDocuments } from '../compare';

let id = 0;
const by = (author: string) => `w:id="${++id}" w:author="${author}" w:date="2026-01-02T00:00:00Z"`;
const t = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const ins = (author: string, text: string) => `<w:ins ${by(author)}>${t(text)}</w:ins>`;
const cut = (author: string, text: string) =>
	`<w:del ${by(author)}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
const p = (...content: string[]) => `<w:p>${content.join('')}</w:p>`;
/** A paragraph that is one side of a move, its mark too. */
const moved = (tag: 'moveFrom' | 'moveTo', author: string, name: string, text: string) =>
	`<w:p><w:pPr><w:rPr><w:${tag} ${by(author)}/></w:rPr></w:pPr>` +
	`<w:${tag}RangeStart ${by(author)} w:name="${name}"/>` +
	`<w:${tag} ${by(author)}>${t(text)}</w:${tag}>` +
	`<w:${tag}RangeEnd w:id="${id - 1}"/></w:p>`;

const combine = async (a: string, b: string) =>
	combineDocuments(await docx(a), await docx(b), {
		author: 'Unmarked',
		date: '2026-01-01T00:00:00Z',
	});
const only = (model: DocumentModel, author: string) =>
	acceptAllRevisions(
		rejectAllRevisions(model, {
			authors: [...new Set(listRevisions(model).map((entry) => entry.author))].filter(
				(name) => name !== author,
			),
		}),
	);

describe('a passage one reviewer moved and the other changed', () => {
	const ann =
		moved('moveFrom', 'Ann', 'move1', 'The quick fox ran.') +
		p(t('Middle.')) +
		moved('moveTo', 'Ann', 'move1', 'The quick fox ran.') +
		p(t('End.'));

	it('shows typed text where the passage went', async () => {
		const bo =
			p(t('The quick '), ins('Bo', 'red '), t('fox ran.')) + p(t('Middle.')) + p(t('End.'));
		for (const { model, conflicts } of [await combine(ann, bo), await combine(bo, ann)]) {
			expect(bodyText(acceptAllRevisions(model))).toEqual([
				'Middle.',
				'The quick red fox ran.',
				'End.',
			]);
			expect(bodyText(rejectAllRevisions(model))).toEqual([
				'The quick fox ran.',
				'Middle.',
				'End.',
			]);
			expect(bodyText(only(model, 'Ann'))).toEqual(['Middle.', 'The quick fox ran.', 'End.']);
			expect(conflicts.text).toBe(1);
		}
	});

	it('keeps text typed at the edges of a moved paragraph with it', async () => {
		const bo =
			p(ins('Bo', 'Well. '), t('The quick fox ran.'), ins('Bo', ' Fast.')) +
			p(t('Middle.')) +
			p(t('End.'));
		const { model } = await combine(ann, bo);
		expect(bodyText(acceptAllRevisions(model))).toEqual([
			'Middle.',
			'Well. The quick fox ran. Fast.',
			'End.',
		]);
	});

	it('deletes at the new place what the other reviewer deleted', async () => {
		const bo = p(t('The '), cut('Bo', 'quick '), t('fox ran.')) + p(t('Middle.')) + p(t('End.'));
		for (const { model } of [await combine(ann, bo), await combine(bo, ann)]) {
			expect(bodyText(acceptAllRevisions(model))).toEqual(['Middle.', 'The fox ran.', 'End.']);
			expect(bodyText(rejectAllRevisions(model))).toEqual([
				'The quick fox ran.',
				'Middle.',
				'End.',
			]);
			expect(bodyText(only(model, 'Ann'))).toEqual(['Middle.', 'The quick fox ran.', 'End.']);
		}
	});

	it('leaves text typed beside a moved sentence at its place', async () => {
		const sentence =
			p(
				t('One. '),
				`<w:moveFromRangeStart ${by('Ann')} w:name="s"/><w:moveFrom ${by('Ann')}>${t('Two. ')}</w:moveFrom><w:moveFromRangeEnd w:id="${id - 1}"/>`,
				t('Three.'),
			) +
			p(
				t('Four. '),
				`<w:moveToRangeStart ${by('Ann')} w:name="s"/><w:moveTo ${by('Ann')}>${t('Two. ')}</w:moveTo><w:moveToRangeEnd w:id="${id - 1}"/>`,
			);
		const bo = p(t('One. '), ins('Bo', 'New. '), t('Two. Three.')) + p(t('Four. '));
		const { model } = await combine(sentence, bo);
		expect(bodyText(acceptAllRevisions(model))).toEqual(['One. New. Three.', 'Four. Two. ']);
	});
});

const cell = (text: string, mark = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/>${mark}</w:tcPr>${p(text && t(text))}</w:tc>`;
const typedCell = (...content: string[]) =>
	`<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/></w:tcPr>${p(...content)}</w:tc>`;
const row = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`;
const insRow = (author: string, ...texts: string[]) =>
	`<w:tr><w:trPr><w:ins ${by(author)}/></w:trPr>${texts
		.map((text) => typedCell(ins(author, text)))
		.join('')}</w:tr>`;
const table = (columns: number, ...rows: string[]) =>
	`<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="1000"/>'.repeat(columns)}</w:tblGrid>${rows.join('')}</w:tbl>` +
	p();
const cellIns = (author: string) => `<w:cellIns ${by(author)}/>`;
const texts = (model: DocumentModel) =>
	model.blocks
		.filter((block): block is Table => block.type === 'table')
		.map((block) =>
			block.rows.map((cells) =>
				cells.map((item) =>
					item.paragraphs.map(({ runs }) => runs.map(({ text }) => text).join('')).join('|'),
				),
			),
		);

describe('a table one reviewer gave another column', () => {
	it('keeps one table with the tracked column and the other changes', async () => {
		const ann = table(
			3,
			row(cell('A'), cell('New', cellIns('Ann')), cell('B')),
			row(cell('C'), cell('', cellIns('Ann')), cell('D')),
		);
		const bo = table(
			2,
			row(cell('A'), typedCell(t('B'), ins('Bo', ' more'))),
			row(cell('C'), cell('D')),
			insRow('Bo', 'E', 'F'),
		);
		for (const { model, bytes } of [await combine(ann, bo), await combine(bo, ann)]) {
			expect(texts(acceptAllRevisions(model))).toEqual([
				[
					['A', 'New', 'B more'],
					['C', '', 'D'],
					['E', '', 'F'],
				],
			]);
			const rejected = rejectAllRevisions(model);
			expect(texts(rejected)).toEqual([
				[
					['A', 'B'],
					['C', 'D'],
				],
			]);
			const loaded = await loadDocx(bytes);
			const saved = await loadDocx(await loaded.save(rejectAllRevisions(loaded.model)));
			expect(texts(saved.model)).toEqual(texts(rejected));
			expect(saved.model.blocks.find((block) => block.type === 'table')).toMatchObject({
				grid: [1000, 1000],
			});
		}
	});

	it('marks a column one copy has without tracking', async () => {
		const plain = table(2, row(cell('A'), cell('B')), row(cell('C'), cell('D')));
		const wider = table(
			3,
			row(cell('A'), cell('B'), cell('Total')),
			row(cell('C'), cell('D'), cell('9')),
		);
		const added = (await combine(plain, wider)).model;
		expect(listRevisions(added).map(({ kind, author }) => `${kind} ${author}`)).toContain(
			'cellInsert Unmarked',
		);
		expect(texts(acceptAllRevisions(added))).toEqual(
			texts((await loadDocx(await docx(wider))).model),
		);
		expect(texts(rejectAllRevisions(added))).toEqual(
			texts((await loadDocx(await docx(plain))).model),
		);
		const removed = (await combine(wider, plain)).model;
		expect(texts(acceptAllRevisions(removed))).toEqual(
			texts((await loadDocx(await docx(plain))).model),
		);
		expect(texts(rejectAllRevisions(removed))).toEqual(
			texts((await loadDocx(await docx(wider))).model),
		);
	});

	it('shows a column both copies hold from a third reviewer once', async () => {
		const wide = (last: string) =>
			table(
				3,
				row(cell('A'), cell('B'), cell('Cal', cellIns('Cal'))),
				row(cell('C'), last, cell('x', cellIns('Cal'))),
			);
		const { model } = await combine(wide(cell('D')), wide(typedCell(t('D'), ins('Bo', '!'))));
		expect(texts(acceptAllRevisions(model))).toEqual([
			[
				['A', 'B', 'Cal'],
				['C', 'D!', 'x'],
			],
		]);
	});

	it('shows the table twice where the columns cannot be told apart', async () => {
		const { model, conflicts } = await combine(
			table(2, row(cell('A'), cell('B'))),
			table(3, row(cell('X'), cell('Y'), cell('Z'))),
		);
		expect(texts(model)).toHaveLength(2);
		expect(conflicts.text).toBe(1);
	});
});
