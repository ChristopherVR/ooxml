// @vitest-environment jsdom
import { twips } from 'ooxml-core/docx';
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import {
	createDocument,
	loadDocx,
	saveDocx,
	type Block,
	type DocumentModel,
	type Table,
} from 'ooxml-core/docx';
import { EditorState } from 'prosemirror-state';
import { docToModel, modelToDoc } from './model-adapter';
import { at } from './test-support';

it('keeps authored table properties when an older collaboration client omits them', async () => {
	const model = createDocument();
	const properties = {
		look: { firstRow: true, lastColumn: true },
		layout: 'fixed',
		grid: [twips(2400)],
		widthTwips: twips(2400),
		borders: { top: { style: 'double', color: '#123456' } },
	} as const;
	model.blocks = [
		{
			type: 'table',
			id: 'legacy',
			...properties,
			grid: [...properties.grid],
			rows: [
				[
					{
						widthPercent: 0.5,
						paragraphs: [{ type: 'paragraph', id: 'cell', runs: [{ text: 'Cell' }] }],
					},
				],
			],
		},
	];
	const doc = modelToDoc(model);
	const source = doc.firstChild!;
	const absentCellWidth = EditorState.create({ doc }).tr.setNodeAttribute(2, 'widthPercent', null);
	const legacy = doc.type.create(doc.attrs, [
		source.type.create({ id: 'legacy' }, absentCellWidth.doc.firstChild!.content),
	]);
	const loaded = await loadDocx(await saveDocx(docToModel(legacy, model)));
	expect(loaded.model.blocks[0]).toMatchObject({
		...properties,
		borders: { top: expect.objectContaining(properties.borders.top) },
		rows: [[expect.objectContaining({ widthPercent: 0.5 })]],
	});
	const current = EditorState.create({ doc })
		.tr.setNodeAttribute(0, 'widthTwips', null)
		.setNodeAttribute(0, 'widthPercent', 1);
	const updated = docToModel(current.doc, model).blocks[0];
	expect(updated).toMatchObject({ widthPercent: 1 });
	expect(updated).not.toHaveProperty('widthTwips');
});

function mergedTableModel(): DocumentModel {
	const model = createDocument();
	const table: Table = {
		type: 'table',
		id: 'tbl',
		structureEditable: false,
		grid: [twips(1000), twips(2000)],
		rows: [
			[
				{
					paragraphs: [{ type: 'paragraph', id: 'a', runs: [{ text: 'A' }] }],
					verticalMerge: 'restart',
					shadingFill: '#ABCDEF',
				},
				{
					paragraphs: [{ type: 'paragraph', id: 'b', runs: [{ text: 'B' }] }],
					nestedTables: [{ rows: [[{ text: 'Nested' }]] }],
				},
			],
			[
				{
					paragraphs: [{ type: 'paragraph', id: 'a-continue', runs: [{ text: '' }] }],
					verticalMerge: 'continue',
				},
				{ paragraphs: [{ type: 'paragraph', id: 'd', runs: [{ text: 'D' }] }] },
			],
		],
	};
	model.blocks = [table];
	return model;
}

describe('merged table rendering and structure-preserving edits', () => {
	it('renders a vertical merge as rowspan and omits the continuation cell from the visible doc', () => {
		const model = mergedTableModel();
		const doc = modelToDoc(model);
		const table = doc.firstChild!;
		expect(table.childCount).toBe(2); // two rows
		expect(table.child(0).childCount).toBe(2); // row 0: both cells visible
		expect(table.child(0).child(0).attrs.rowspan).toBe(2);
		expect(table.child(0).child(0).attrs.shadingFill).toBe('#ABCDEF');
		expect(table.child(1).childCount).toBe(1); // row 1: only the non-merged cell
		expect(table.child(1).child(0).firstChild?.textContent).toBe('D');
	});

	it('renders a nested table as a read-only preview node', () => {
		const model = mergedTableModel();
		const doc = modelToDoc(model);
		const cellB = doc.firstChild!.child(0).child(1);
		const preview = cellB.lastChild!;
		expect(preview.type.name).toBe('nestedTablePreview');
		expect(JSON.parse(String(preview.attrs.rowsJson))).toEqual([[{ text: 'Nested' }]]);
	});

	it('edits paragraph text inside a merged table while preserving merges, shading and the nested preview', () => {
		const model = mergedTableModel();
		const doc = modelToDoc(model);
		const state = EditorState.create({ doc });
		// Find the "D" paragraph's text position and insert at its end.
		let pos = -1;
		state.doc.descendants((node, at) => {
			if (node.isText && node.text === 'D') pos = at + 1;
		});
		const tr = state.tr.insertText('-edited', pos);
		const next = docToModel(tr.doc, model);
		const table = next.blocks[0] as Table;
		expect(table.rows).toHaveLength(2);
		const cellAt = (row: number, column: number) => at(at(table.rows, row), column);
		expect(cellAt(0, 0)).toMatchObject({ verticalMerge: 'restart', shadingFill: '#ABCDEF' });
		expect(cellAt(1, 0)).toMatchObject({ verticalMerge: 'continue' });
		expect(cellAt(0, 1).nestedTables).toEqual([{ rows: [[{ text: 'Nested' }]] }]);
		expect(at(at(cellAt(1, 1).paragraphs, 0).runs, 0).text).toBe('D-edited');
	});

	it('edits a paragraph inside a real nested table and saves it', async () => {
		const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
		const xml = `<w:document xmlns:w="${ns}"><w:body><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
<w:tr><w:tc><w:p><w:r><w:t>Outer</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>N1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>N2</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>After</w:t></w:r></w:p></w:tc></w:tr>
</w:tbl><w:sectPr/></w:body></w:document>`;
		const zip = new JSZip();
		zip.file('word/document.xml', xml);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const doc = modelToDoc(loaded.model);
		const cell = doc.firstChild!.child(0).child(0);
		expect(cell.childCount).toBe(3);
		expect(cell.child(1).type.name).toBe('table');
		expect(cell.child(1).attrs.structureEditable).toBe(false);
		const state = EditorState.create({ doc });
		let pos = -1;
		state.doc.descendants((node, at) => {
			if (node.isText && node.text === 'N2') pos = at + 2;
		});
		const next = docToModel(state.tr.insertText('!', pos).doc, loaded.model);
		const saved = await JSZip.loadAsync(await loaded.save(next));
		const savedXml = (await saved.file('word/document.xml')?.async('string')) ?? '';
		expect(savedXml).toContain('N2!');
		expect(savedXml).toContain('Outer');
		expect(savedXml).toContain('After');
		expect(savedXml.match(/<w:tbl>/g)).toHaveLength(2);
	});

	it('round-trips a real merged-table DOCX package end to end through save', async () => {
		const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
		const xml = `<w:document xmlns:w="${ns}"><w:body><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>
<w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr>
<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t/></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc></w:tr>
</w:tbl><w:sectPr/></w:body></w:document>`;
		const zip = new JSZip();
		zip.file('word/document.xml', xml);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const doc = modelToDoc(loaded.model);
		const state = EditorState.create({ doc });
		let pos = -1;
		state.doc.descendants((node, at) => {
			if (node.isText && node.text === 'D') pos = at + 1;
		});
		const next = docToModel(state.tr.insertText('!', pos).doc, loaded.model);
		const saved = await JSZip.loadAsync(await loaded.save(next));
		const savedXml = await saved.file('word/document.xml')?.async('string');
		expect(savedXml).toContain('D!');
		expect(savedXml).toContain('<w:vMerge w:val="restart"');
		expect(savedXml).toMatch(/<w:vMerge\s*\/>/);
	});
});

describe('a table the loaded document did not have', () => {
	const paragraph = (id: string) => ({ type: 'paragraph' as const, id, runs: [{ text: id }] });
	const shape = (table: Table): unknown =>
		table.rows.map((row) =>
			row.map((cell) => [
				cell.gridSpan ?? 1,
				cell.verticalMerge ?? '',
				...(cell.sourceBlocks ?? cell.paragraphs).map((block) =>
					block.type === 'table' ? shape(block) : block.runs.map((run) => run.text).join(''),
				),
			]),
		);
	it('keeps its merged cells and the tables in its cells', async () => {
		const inner = (id: string, blocks: Block[] = [paragraph(`${id}1`)]): Table => ({
			type: 'table',
			id,
			grid: [twips(900), twips(900)],
			rows: [
				[
					{ paragraphs: blocks.filter((b) => b.type === 'paragraph'), sourceBlocks: blocks },
					{ paragraphs: [paragraph(`${id}2`)] },
				],
			],
		});
		const table: Table = {
			type: 'table',
			id: 'new',
			grid: [twips(2000), twips(2000)],
			rows: [
				[{ paragraphs: [paragraph('wide')], gridSpan: 2 }],
				[
					{ paragraphs: [paragraph('tall')], verticalMerge: 'restart', textDirection: 'btLr' },
					{
						paragraphs: [paragraph('x'), paragraph('y')],
						sourceBlocks: [
							paragraph('x'),
							inner('in', [paragraph('deep'), inner('deeper'), paragraph('end')]),
							paragraph('y'),
						],
					},
				],
				[
					{ paragraphs: [paragraph('')], verticalMerge: 'continue' },
					{ paragraphs: [paragraph('z')] },
				],
			],
		};
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>`,
		);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const base = loaded.model;
		const doc = modelToDoc({ ...base, blocks: [table, ...base.blocks] });
		const model = docToModel(doc, base);
		expect(shape(model.blocks[0] as Table)).toEqual(shape(table));
		expect((model.blocks[0] as Table).rows[1]![0]!.textDirection).toBe('btLr');
		const again = await loadDocx(await loaded.save(model));
		expect(shape(again.model.blocks[0] as Table)).toEqual(shape(table));
	});
});

it('opens a document with tables that have no row', () => {
	const line = (id: string) => ({ type: 'paragraph' as const, id, runs: [{ text: id }] });
	const rowless: Table = { type: 'table', id: 'none', rows: [] };
	const outer: Table = {
		type: 'table',
		id: 'outer',
		structureEditable: false,
		rows: [[{ paragraphs: [line('inside')], sourceBlocks: [rowless, line('inside')] }]],
	};
	const doc = modelToDoc({ ...createDocument(), blocks: [rowless, outer, line('after')] });
	expect(doc.childCount).toBe(2);
	expect(doc.textContent).toBe('insideafter');
});
