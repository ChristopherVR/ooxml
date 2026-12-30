import { expect, test } from 'vitest';
import { inspectDocx, setDocxRunText } from '../docx';
import { validateDocumentDraft } from '../outline-input';
import { editVsdx } from '../../visio/edit';
import { inspectVisio } from '../visio';
import { inspectXlsx, readXlsxRange } from '../xlsx';
import { findAutomationTool } from './index';

function create(name: string, input: unknown) {
	const tool = findAutomationTool(name);
	if (tool?.kind !== 'create') throw new Error(name);
	return tool.run(input);
}

test('a drafted Word table reopens with a repeating header and editable cell runs', async () => {
	const blocks = [
		{ type: 'title', text: 'Rollout' },
		{ type: 'heading', level: 2, text: 'Ownership' },
		{
			type: 'table',
			rows: [
				['Task', 'Owner'],
				['Review', 'Mai'],
			],
		},
		{ type: 'numbered', items: ['Approve', 'Send'] },
	];
	validateDocumentDraft({ type: 'docx', blocks });
	const bytes = await create('docx_create', { blocks });
	const doc = await inspectDocx(bytes);
	expect(doc.blocks.slice(0, 2)).toMatchObject([{ style: 'Title' }, { style: 'Heading2' }]);
	const table = doc.blocks[2];
	if (table?.type !== 'table') throw new Error('Missing table');
	expect(table.rowProperties?.[0]?.header).toBe(true);
	expect(table.rows[0]?.[0]?.paragraphs[0]?.runs[0]).toMatchObject({ text: 'Task', bold: true });
	const paragraph = table.rows[1]![1]!.paragraphs[0]!;
	const edited = await setDocxRunText(bytes, paragraph.id, 0, 'Ana');
	const reopened = await inspectDocx(edited.bytes);
	expect(JSON.stringify(reopened.blocks[2])).toContain('Ana');
	expect(reopened.blocks[3]).toHaveProperty('numbering');
	await expect(create('docx_create', { paragraphs: ['Ignored'], blocks })).rejects.toThrow(/both/);
});

test('a populated workbook uses the same formula policy and calculation engine as edits', async () => {
	const data = [
		{
			name: 'Orders',
			rows: [
				['Units', 'Cost'],
				[4, '=A2*25'],
			],
		},
	];
	validateDocumentDraft({ type: 'xlsx', sheets: data });
	const bytes = await create('xlsx_create', { data });
	expect((await readXlsxRange(bytes, 0, 'B2')).cells[0]).toMatchObject({
		formula: 'A2*25',
		value: 100,
	});
	await expect(create('xlsx_create', { sheets: ['Other'], data })).rejects.toThrow(/both/);
	await expect(
		create('xlsx_create', { data: [{ name: 'Orders', rows: [['=WEBSERVICE(A1)']] }] }),
	).rejects.toThrow(/A1.*refused/);
});

test('a workbook draft keeps identifiers and labels as text and opens on the first sheet', async () => {
	const labels = ['001237', '1/2', '10%', 'TRUE', '12.30', 12.3, false, 0];
	const data = [
		{ name: 'Summary', rows: [['Total', '=Orders!F1+Orders!H1']] },
		{ name: 'Orders', rows: [labels] },
	];
	const bytes = await create('xlsx_create', { data });
	expect((await inspectXlsx(bytes)).activeSheet).toBe(0);
	const { cells } = await readXlsxRange(bytes, 1, 'A1:H1');
	expect(cells.map((cell) => cell.value)).toEqual(labels);
	expect((await readXlsxRange(bytes, 0, 'B1')).cells[0]).toMatchObject({
		formula: 'Orders!F1+Orders!H1',
		value: 12.3,
	});
});

test('a Visio process retains connector endpoints when a step moves', async () => {
	const steps = ['Receive order', 'Check stock', 'Ship order'];
	validateDocumentDraft({ type: 'vsdx', steps });
	const bytes = await create('visio_create', { steps });
	const [page] = (await inspectVisio(bytes)).pages;
	expect(page?.shapes.slice(0, 3).map((s) => s.text)).toEqual(steps);
	expect(page?.connectors.map((c) => c.toShapeId)).toEqual(['1', '2', '2', '3']);
	const moved = await editVsdx(bytes, [
		{ type: 'move-shape', pageId: '0', shapeId: '2', x: 2.7, y: 2.3 },
	]);
	const [after] = (await inspectVisio(moved.bytes)).pages;
	expect(after?.connectors).toEqual(page?.connectors);
	expect(after?.shapes[1]?.transform).not.toEqual(page?.shapes[1]?.transform);
	await expect(create('visio_create', { steps: ['Only'] })).rejects.toThrow();
	await expect(create('visio_create', { steps: ['Start', ' '] })).rejects.toThrow();
});

test('malformed actions fail before review and cannot silently drop content', async () => {
	const blocks = [{ type: 'table', rows: [['Name', 'Age'], ['Sam']] }];
	expect(() => validateDocumentDraft({ type: 'docx', blocks })).toThrow(/columns/);
	await expect(create('docx_create', { blocks })).rejects.toThrow(/columns/);
	expect(() =>
		validateDocumentDraft({ type: 'docx', blocks: [{ type: 'heading', level: 4, text: 'H' }] }),
	).toThrow();
	expect(() =>
		validateDocumentDraft({ type: 'xlsx', sheets: [{ name: 'S', rows: [[{}]] }] }),
	).toThrow();
	expect(() =>
		validateDocumentDraft({ type: 'pptx', slides: [{ title: 'A', unknown: 1 }] }),
	).toThrow();
});
