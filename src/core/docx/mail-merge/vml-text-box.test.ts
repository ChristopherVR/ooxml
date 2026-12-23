import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { listMergeFields, loadDocx, mergeFields } from '../index';
import type { Block, InlineImage } from '../model';
import { code, complex, marker, paragraph, run, simple, template } from './test-fixture';
import { finishMailMerge, mailMergeDelimitedText } from './index';

const VML = 'xmlns:v="urn:schemas-microsoft-com:vml"';
const box = (inner: string, style = 'width:150pt;height:75pt') =>
	`<v:shape ${VML} type="#_x0000_t202" style="${style}"><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:shape>`;
const pict = (inner: string) => `<w:r><w:pict>${inner}</w:pict></w:r>`;
const text = (blocks: readonly Block[]): string[] =>
	blocks.flatMap((block) =>
		block.type === 'paragraph' ? [block.runs.map((item) => item.text).join('')] : [],
	);
const images = (blocks: readonly Block[]): InlineImage[] =>
	blocks.flatMap((block) =>
		block.type === 'paragraph' ? block.runs.flatMap((item) => item.image ?? []) : [],
	);
const xmlOf = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');

describe('merge fields in text boxes that only VML holds', () => {
	it('fills and saves the story of the box and keeps its shape', async () => {
		const loaded = await template(
			paragraph(pict(box(paragraph(run('To ') + simple('MERGEFIELD Name')) + paragraph('')))),
		);
		const { model, results } = await mergeFields(
			loaded.model,
			{ values: { Name: 'Ada' } },
			{ unlink: true },
		);
		expect(results).toMatchObject([{ name: 'Name', story: 'textBox', status: 'filled' }]);
		const bytes = await loaded.save(model);
		const xml = await xmlOf(bytes);
		expect(xml).toContain('type="#_x0000_t202"');
		expect(xml).not.toContain('MERGEFIELD');
		const [image] = images((await loadDocx(bytes)).model.blocks);
		expect(text(image!.textBoxContent!.blocks)).toEqual(['To Ada', '']);
	});

	it('writes one box for each record', async () => {
		const loaded = await template(
			paragraph(pict(box(paragraph(simple('MERGEFIELD Name'))))) + '<w:sectPr/>',
		);
		const merged = finishMailMerge(
			loaded.model,
			await mailMergeDelimitedText('Name\nAda\nBea').read(),
		);
		const reopened = await loadDocx(await loaded.save(merged.document));
		expect(
			images(reopened.model.blocks).map((image) => text(image.textBoxContent!.blocks)),
		).toEqual([['Ada'], ['Bea']]);
	});

	it('fills a box that shares its picture element with another shape, and one in a group', async () => {
		const rect = `<v:rect ${VML} style="width:10pt;height:10pt"/>`;
		const group = `<v:group ${VML} style="width:100pt;height:100pt" coordsize="100,100">${box(
			paragraph(simple('MERGEFIELD Name')),
			'left:0;top:0;width:100;height:100',
		)}</v:group>`;
		const loaded = await template(
			paragraph(pict(box(paragraph(simple('MERGEFIELD Name'))) + rect)) + paragraph(pict(group)),
		);
		const { model } = await mergeFields(
			loaded.model,
			{ values: { Name: 'Ada' } },
			{ unlink: true },
		);
		const bytes = await loaded.save(model);
		expect(await xmlOf(bytes)).toContain('<v:rect');
		const [first, second] = images((await loadDocx(bytes)).model.blocks);
		expect(text(first!.textBoxContent!.blocks)).toEqual(['Ada']);
		expect(text(second!.shape!.groupChildren![0]!.textBoxContent!.blocks)).toEqual(['Ada']);
	});
});

describe('a field that begins before a table and ends in it', () => {
	const table = (first: string) =>
		`<w:tbl><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid><w:tr><w:tc>${paragraph(first)}</w:tc><w:tc>${paragraph(run('B'))}</w:tc></w:tr></w:tbl>`;
	const opening = (instruction: string) =>
		paragraph(
			run('Dear ') + marker('begin') + code(instruction) + marker('separate') + run('saved'),
		);
	const cells = (blocks: readonly Block[]) =>
		blocks.flatMap((block) =>
			block.type === 'table' ? block.rows.flat().map((cell) => text(cell.paragraphs).join()) : [],
		);

	it('takes its value above the table, which keeps the rest of its first cell', async () => {
		const loaded = await template(
			opening(' MERGEFIELD Name ') +
				table(run('old') + marker('end') + run(' kept ') + simple('MERGEFIELD Name')),
		);
		for (const unlink of [true, false]) {
			const { model } = await mergeFields(loaded.model, { values: { Name: 'Ada' } }, { unlink });
			const { blocks } = (await loadDocx(await loaded.save(model))).model;
			expect(text(blocks)[0]).toBe('Dear Ada');
			expect(cells(blocks)).toEqual([' kept Ada', 'B']);
		}
	});

	it('evaluates an IF whose branches stand before the table', async () => {
		const loaded = await template(
			paragraph(
				marker('begin') +
					code(' IF ') +
					complex(code(' MERGEFIELD Name '), 'x') +
					code(' = "Ada" "yes" "no" ') +
					marker('separate') +
					run('saved'),
			) + table(marker('end')),
		);
		const { model } = await mergeFields(
			loaded.model,
			{ values: { Name: 'Ada' } },
			{ unlink: true },
		);
		expect(text(model.blocks)[0]).toBe('yes');
		expect(cells(model.blocks)).toEqual(['', 'B']);
	});

	it('leaves the cell as it was when the field keeps its saved result', async () => {
		const loaded = await template(
			paragraph(
				run('Dear ') +
					complex(code(' MERGEFIELD Name '), 'x') +
					run(' ') +
					marker('begin') +
					code(' REF bm ') +
					marker('separate') +
					run('text'),
			) + table(run('tail') + marker('end') + run(' rest')),
		);
		const { model, results } = await mergeFields(loaded.model, { values: { Name: 'Ada' } });
		expect(results).toHaveLength(1);
		expect(text(model.blocks)[0]).toBe('Dear Ada text');
		expect(model.blocks[1]).toEqual(loaded.model.blocks[1]);
		const { blocks } = (await loadDocx(await loaded.save(model))).model;
		expect(text(blocks)[0]).toBe('Dear Ada text');
		expect(cells(blocks)).toEqual(['tail rest', 'B']);
	});

	it('leaves the cell as it was when the field has no value and is kept', async () => {
		const loaded = await template(
			opening(' MERGEFIELD Name ') + table(run('old') + marker('end') + run(' rest')),
		);
		const { model, results } = await mergeFields(loaded.model, { values: {} }, { missing: 'keep' });
		expect(results.map((result) => result.status)).toEqual(['missing']);
		expect(model.blocks).toEqual(loaded.model.blocks);
	});

	it('merges the fields on both sides of the end once each', async () => {
		const loaded = await template(
			opening(' REF bm ') +
				table(
					simple('MERGEFIELD Name') + marker('end') + run(' and ') + simple('MERGEFIELD Other'),
				),
		);
		expect((await listMergeFields(loaded.model)).fields.map((field) => field.name)).toEqual([
			'Name',
			'Other',
		]);
		const { model, results } = await mergeFields(
			loaded.model,
			{ values: { Name: 'Ada', Other: 'Bea' } },
			{ unlink: true },
		);
		expect(results.map((result) => result.name)).toEqual(['Name', 'Other']);
		expect(text(model.blocks)[0]).toBe('Dear saved');
		expect(cells(model.blocks)).toEqual(['Ada and Bea', 'B']);
	});

	it('keeps the saved results when two fields are open before the table', async () => {
		const loaded = await template(
			paragraph(
				marker('begin') +
					code(' REF bm ') +
					marker('separate') +
					marker('begin') +
					code(' MERGEFIELD Name ') +
					marker('separate') +
					run('saved'),
			) + table(run('a') + marker('end') + run('b') + marker('end') + run('c')),
		);
		const { model } = await mergeFields(loaded.model, { values: { Name: 'Ada' } });
		expect(text(model.blocks)[0]).toBe('saved');
		expect(cells(model.blocks)).toEqual(['abc', 'B']);
	});

	it('keeps the saved result of a field that ends in a later cell', async () => {
		const loaded = await template(
			opening(' MERGEFIELD Name ') + table(run('old')).replace(run('B'), run('B') + marker('end')),
		);
		const { model } = await mergeFields(loaded.model, { values: { Name: 'Ada' } });
		expect(text(model.blocks)[0]).toBe('Dear saved');
		expect(cells(model.blocks)).toEqual(['old', 'B']);
	});
});
