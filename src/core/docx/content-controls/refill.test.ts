// Filling an already filled document again from its template when a table lost every control:
// its repeated row got no item (#1117).
import { describe, expect, it } from 'vitest';
import { documentParagraphs } from '../cell-blocks';
import type { Block, DocumentModel } from '../model';
import { fillContentControls, readContentControls } from './index';
import { cell, paragraph, run, saveAndReload, sdt, table, template } from './test-fixture';

const texts = (blocks: readonly Block[]) =>
	documentParagraphs(blocks).map((entry) => entry.runs.map((r) => r.text).join(''));

describe('a table whose repeated row got no item (#1117)', () => {
	const header = (inControl: boolean) =>
		`<w:tr><w:trPr><w:tblHeader/></w:trPr>${cell(paragraph(inControl ? sdt('column_title', run('Item')) : run('Item')))}${cell(paragraph(run('Qty')))}</w:tr>`;
	const build = (inControl = false) =>
		template(
			table(
				header(inControl) +
					`<w:tr>${cell(paragraph(sdt('item_template_name', run('n'))))}${cell(paragraph(sdt('item_template_qty', run('q'))))}</w:tr>`,
			) +
				paragraph(run('')) +
				paragraph(run('Total ') + sdt('grand_total', run('t'))),
		);
	const data = (items: { name: string; qty: string }[]) => ({
		values: { grand_total: '9' },
		repeat: { item_template: items },
	});
	const tables = (model: DocumentModel) =>
		model.blocks.flatMap((block) =>
			block.type === 'table'
				? [block.rows.map((row) => row.map((c) => texts(c.paragraphs).join('')).join(' / '))]
				: [],
		);

	it('keeps one header-only table however often it is filled again', async () => {
		for (const inControl of [false, true]) {
			const loaded = await build(inControl);
			const fill = (model: DocumentModel, from?: DocumentModel) =>
				fillContentControls(model, data([]), from ? { template: from } : {}).model;
			const once = fill(loaded.model);
			const twice = fill(once, loaded.model);
			const thrice = fill(twice, loaded.model);
			for (const model of [once, twice, thrice]) expect(tables(model)).toEqual([['Item / Qty']]);
			const saved = await saveAndReload(loaded, thrice);
			expect(saved.xml.match(/<w:tbl>/g)).toHaveLength(1);
			expect(texts(saved.model.blocks)).toEqual(texts(once.blocks));
		}
	});

	it('fills the emptied table with the new items, and empties it again', async () => {
		const loaded = await build();
		const empty = fillContentControls(loaded.model, data([])).model;
		const one = fillContentControls(empty, data([{ name: 'Pen', qty: '2' }]), {
			template: loaded.model,
		}).model;
		expect(tables(one)).toEqual([['Item / Qty', 'Pen / 2']]);
		const fresh = fillContentControls(loaded.model, data([{ name: 'Pen', qty: '2' }])).model;
		expect(texts(one.blocks)).toEqual(texts(fresh.blocks));
		expect(readContentControls(one)).toEqual(readContentControls(fresh));
		const again = fillContentControls(one, data([]), { template: loaded.model }).model;
		expect(tables(again)).toEqual([['Item / Qty']]);
	});

	it('keeps a table the user added that is not what is left of the template', async () => {
		const loaded = await build();
		const empty = fillContentControls(loaded.model, data([])).model;
		const mine = (await template(table(`<w:tr>${cell(paragraph(run('Mine')))}</w:tr>`))).model
			.blocks[0]!;
		const edited: DocumentModel = {
			...empty,
			blocks: [...empty.blocks.slice(0, 1), mine, ...empty.blocks.slice(1)],
		};
		const refilled = fillContentControls(edited, data([]), { template: loaded.model }).model;
		expect(tables(refilled)).toEqual([['Item / Qty'], ['Mine']]);
	});
});
