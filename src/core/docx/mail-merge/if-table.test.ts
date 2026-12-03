import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { listMergeFields, loadDocx, mergeFields } from '../index';
import type { Block, Paragraph } from '../model';
import { code, marker, paragraph, run, simple, template } from './test-fixture';

const text = (paragraph: Paragraph) => paragraph.runs.map((run) => run.text).join('');
const content = (blocks: readonly Block[]) =>
	blocks.map((block) =>
		block.type === 'paragraph'
			? text(block)
			: block.rows.map((row) => row.map((cell) => cell.paragraphs.map(text).join('\n'))),
	);

const TABLE = [
	['Lorem', '10.00'],
	['Ipsum', '20.00'],
];
const fixture = async (name: string) =>
	new Uint8Array(await readFile(new URL(`./__fixtures__/${name}.docx`, import.meta.url)));
const EXPECTED = [
	'Before.',
	'Lorem ipsum dolor sit amet, ref A-1.',
	TABLE,
	'Consectetur adipiscing elit.',
	'After.',
];

it.each([
	{ file: 'if-two-paragraphs', table: false },
	{ file: 'if-with-table', table: true },
])('writes the selected IF branch from $file (#675)', async ({ file, table }) => {
	const loaded = await loadDocx(await fixture(file));
	const { fields } = await listMergeFields(loaded.model);
	expect(fields.map(({ name, nested }) => ({ name, nested }))).toEqual([
		{ name: 'ref', nested: true },
		{ name: 'ref', nested: true },
	]);
	const { model, results } = await mergeFields(
		loaded.model,
		{ values: { ref: 'A-1' } },
		{ unlink: true },
	);
	expect(results).toEqual([
		{ name: 'ref', story: 'body', status: 'filled' },
		{ name: 'ref', story: 'body', status: 'filled' },
	]);
	const reopened = await loadDocx(await loaded.save(model));
	expect(content(reopened.model.blocks)).toEqual(
		table ? EXPECTED : EXPECTED.filter((block) => typeof block === 'string'),
	);
	expect((await listMergeFields(reopened.model)).fields).toEqual([]);
});

it('omits the unselected table branch from the saved merge (#675)', async () => {
	const loaded = await loadDocx(await fixture('if-with-table'));
	const { model, results } = await mergeFields(
		loaded.model,
		{ values: { ref: '' } },
		{ unlink: true },
	);
	expect(results).toEqual([{ name: 'ref', story: 'body', status: 'filled' }]);
	const reopened = await loadDocx(await loaded.save(model));
	expect(content(reopened.model.blocks).filter(Boolean)).toEqual(['Before.', 'After.']);
	expect((await listMergeFields(reopened.model)).fields).toEqual([]);
});

it('writes a selected table once when ordinary merge fields stay linked (#675)', async () => {
	const loaded = await loadDocx(await fixture('if-with-table'));
	const { model } = await mergeFields(loaded.model, { values: { ref: 'A-1' } });
	const reopened = await loadDocx(await loaded.save(model));
	expect(content(reopened.model.blocks)).toEqual(EXPECTED);
});

it.each([
	{ ref: 'A-1', names: ['ref', 'ref', 'Amount'], tables: [[['Lorem', '99.00'], TABLE[1]]] },
	{ ref: '', names: ['ref'], tables: [] },
])(
	'only fills fields in the table when the IF selects it, ref=$ref (#675)',
	async ({ ref, names, tables }) => {
		const zip = await JSZip.loadAsync(await fixture('if-with-table'));
		const part = 'word/document.xml';
		const source = await zip.file(part)?.async('string');
		if (source === undefined) throw new Error('Expected the fixture document part');
		expect(source).toContain(run('10.00'));
		zip.file(part, source.replace(run('10.00'), simple('MERGEFIELD Amount', '10.00')));
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const { model, results } = await mergeFields(
			loaded.model,
			{ values: { ref, Amount: '99.00' } },
			{ unlink: true },
		);
		expect(results.map(({ name, status }) => [name, status])).toEqual(
			names.map((name) => [name, 'filled']),
		);
		const reopened = await loadDocx(await loaded.save(model));
		expect(content(reopened.model.blocks).filter(Array.isArray)).toEqual(tables);
	},
);

it('reports the IF itself when its table lies outside a result branch (#675)', async () => {
	const first = marker('begin') + code(' IF ') + simple('MERGEFIELD ref') + code(' = "A-1" ');
	const last = code('"yes" "no" ') + marker('separate') + run('saved') + marker('end');
	const loaded = await template(
		paragraph(first) +
			`<w:tbl><w:tr><w:tc>${paragraph(run('table'))}</w:tc></w:tr></w:tbl>` +
			paragraph(last),
	);
	const { model, results } = await mergeFields(
		loaded.model,
		{ values: { ref: 'A-1' } },
		{ unlink: true },
	);
	expect(results).toEqual([
		{ name: 'IF', story: 'body', status: 'unsupported', reason: expect.any(String) },
	]);
	expect(content(model.blocks)).toEqual(content(loaded.model.blocks));
});

it.each([
	{ discount: '1.00', unlink: true },
	{ discount: '1.00', unlink: false },
	{ discount: '0.00', unlink: true },
	{ discount: '0.00', unlink: false },
])(
	'keeps the text typed in the IF code in its table, discount=$discount unlink=$unlink (#688)',
	async ({ discount, unlink }) => {
		const loaded = await loadDocx(await fixture('if-table-labels-in-code'));
		const { model } = await mergeFields(
			loaded.model,
			{ values: { amount: '10.00', discount } },
			{ unlink },
		);
		const reopened = await loadDocx(await loaded.save(model));
		const rows = [['Lorem total', '10.00']];
		if (discount !== '0.00') rows.push(['Ipsum discount', discount]);
		expect(content(reopened.model.blocks).filter(Array.isArray)).toEqual([rows]);
		expect(content(reopened.model.blocks).filter((block) => typeof block === 'string')).toEqual([
			'Before.',
			'',
			'',
			'After.',
		]);
		if (unlink) expect((await listMergeFields(reopened.model)).fields).toEqual([]);
	},
);
