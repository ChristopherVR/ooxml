import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { cellSourceBlocks } from '../cell-blocks';
import type { Block, DocumentModel, Table } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS, docx, p, tbl, texts } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

const cell = (inner: string, tcPr = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${tcPr}</w:tcPr>${inner}</w:tc>`;
const table = (rows: string[], tblPr = '') =>
	`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>${tblPr}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows
		.map((row) => `<w:tr>${row}</w:tr>`)
		.join('')}</w:tbl>`;
const run = (text: string, rPr = '') =>
	`<w:p><w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

interface Inner {
	shading?: string;
	bold?: boolean;
	jc?: string;
	text?: string;
	extraRow?: boolean;
}
const inner = (options: Inner = {}) =>
	table(
		[
			cell(
				run(options.text ?? 'Inner one', options.bold ? '<w:b/>' : ''),
				options.shading ? `<w:shd w:val="clear" w:color="auto" w:fill="${options.shading}"/>` : '',
			) + cell(run('Inner two')),
			...(options.extraRow ? [cell(run('Added inner row')) + cell(run('More'))] : []),
		],
		options.jc ? `<w:jc w:val="${options.jc}"/>` : '',
	);
/** A body whose table holds `nested` in its first cell. */
const outer = (nested: string) =>
	p('Before the table.') +
	table([cell(run('Outer cell') + nested + '<w:p/>') + cell(run('Right cell'))]) +
	p('After the table.');

async function resolved(bytes: Uint8Array, mode: 'accept' | 'reject'): Promise<DocumentModel> {
	const loaded = await loadDocx(bytes);
	const model =
		mode === 'accept' ? acceptAllRevisions(loaded.model) : rejectAllRevisions(loaded.model);
	const reloaded = (await loadDocx(await loaded.save(model))).model;
	expect(listRevisions(reloaded)).toEqual([]);
	return reloaded;
}

/** The table nested in the first cell of the body's table. */
function nestedTable(model: DocumentModel): Table {
	const top = model.blocks.find((block): block is Table => block.type === 'table')!;
	return top.rows[0]![0]!.sourceBlocks!.find((block): block is Table => block.type === 'table')!;
}
const summary = (model: DocumentModel) => {
	const nested = nestedTable(model);
	return {
		text: texts([nested]),
		bold: nested.rows[0]![0]!.paragraphs[0]!.runs.some((item) => item.bold),
		shading: nested.rows[0]![0]!.shadingFill,
		justification: nested.justification,
		rows: nested.rows.length,
	};
};

describe('compareDocuments nested tables', () => {
	it('resolves a column change inside a nested table', async () => {
		const narrow = await docx(outer(tbl(['A', 'B'])));
		const wide = await docx(outer(tbl(['A', 'C', 'B'])));
		for (const [original, revised] of [
			[narrow, wide],
			[wide, narrow],
		] as const) {
			const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
			expect(listRevisions(result.model).filter((entry) => entry.cell)).toHaveLength(1);
			for (const [mode, expected] of [
				['accept', revised],
				['reject', original],
			] as const) {
				const table = nestedTable(await resolved(result.bytes, mode));
				const source = nestedTable((await loadDocx(expected)).model);
				expect(texts([table])).toEqual(texts([source]));
				expect(table.grid).toEqual(source.grid);
			}
		}
	});

	for (const [name, revised] of [
		['cell shading', { shading: 'FF0000' }],
		['run formatting', { bold: true }],
		['table alignment', { jc: 'center' }],
		['text', { text: 'Inner changed one' }],
		['an added row', { extraRow: true }],
		[
			'everything at once',
			{ shading: '00FF00', bold: true, jc: 'right', text: 'New', extraRow: true },
		],
	] as const)
		for (const reversed of [false, true]) {
			it(`tracks ${name} inside a nested table${reversed ? ' (reversed)' : ''}`, async () => {
				const [a, b] = reversed ? [revised, {}] : [{}, revised];
				const original = await docx(outer(inner(a)));
				const changed = await docx(outer(inner(b)));
				const result = await compareDocuments(original, changed, COMPARE_OPTIONS);
				expect(result.notCompared).not.toContain('tableFormatting');
				expect(listRevisions(result.model).length).toBeGreaterThan(0);
				expect(summary(await resolved(result.bytes, 'accept'))).toEqual(
					summary((await loadDocx(changed)).model),
				);
				expect(summary(await resolved(result.bytes, 'reject'))).toEqual(
					summary((await loadDocx(original)).model),
				);
			});
		}

	it('gives every cell of a table with a property change a w:tcPrChange, as Word does', async () => {
		const result = await compareDocuments(
			await docx(inner() + p('After')),
			await docx(inner({ jc: 'center' }) + p('After')),
			COMPARE_OPTIONS,
		);
		const xml = await (
			await JSZip.loadAsync(result.bytes)
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml.match(/<w:tblPrChange\b/g)).toHaveLength(1);
		expect(xml.match(/<w:tcPrChange\b/g)).toHaveLength(2);
		expect(listRevisions(result.model).map((entry) => entry.kind)).toEqual(['tableChange']);
		expect(result.summary.formatChanges).toBe(1);
	});

	/** Each table of a body with the tables nested in its cells, as text, depth first. */
	const allTables = (model: DocumentModel): string[] => {
		const out: string[] = [];
		const visit = (blocks: readonly Block[], depth: number) => {
			for (const block of blocks)
				if (block.type === 'table') {
					out.push(`${depth}:${texts([block]).join('|')}`);
					for (const row of block.rows)
						for (const item of row) visit(cellSourceBlocks(item), depth + 1);
				}
		};
		visit(model.blocks, 0);
		return out;
	};
	const plain =
		p('Before the table.') +
		table([cell(run('Outer cell') + '<w:p/>') + cell(run('Right cell'))]) +
		p('After the table.');
	const twoRows = (first: string) =>
		p('Before the table.') +
		table([first, cell(run('Second row')) + cell(run('Kept'))]) +
		p('After the table.');

	it.each([
		['gains a nested table', plain, outer(inner())],
		['loses a nested table', outer(inner()), plain],
		[
			'deletes a row holding a nested table',
			twoRows(cell(run('Outer cell') + inner() + '<w:p/>') + cell(run('Right cell'))),
			p('Before the table.') +
				table([cell(run('Second row')) + cell(run('Kept'))]) +
				p('After the table.'),
		],
	])('shows a cell that %s inserted or deleted whole', async (_name, before, after) => {
		const original = await docx(before);
		const changed = await docx(after);
		const result = await compareDocuments(original, changed, COMPARE_OPTIONS);
		expect(result.notCompared).toEqual([]);
		expect(result.warnings).toEqual([]);
		expect(listRevisions(result.model).length).toBeGreaterThan(0);
		expect(allTables(await resolved(result.bytes, 'accept'))).toEqual(
			allTables((await loadDocx(changed)).model),
		);
		expect(allTables(await resolved(result.bytes, 'reject'))).toEqual(
			allTables((await loadDocx(original)).model),
		);
	});
});
