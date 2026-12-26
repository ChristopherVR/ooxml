import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx, saveDocx, type Table } from './index';
import { tableCellStyle, tableStyle } from './ui';
import { tableCellViews, tableViewAttrs } from './ui/table-cell-views';
import { mirrorTable } from './layout/mirror-table';
import type { LayoutTable } from './layout/input';
import { wordTableBytes } from './test-support/word-tables';

const cell = (text: string) =>
	`<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const body = (properties: string) =>
	`<w:tbl><w:tblPr>${properties}</w:tblPr><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid><w:tr>${cell('a')}${cell('b')}</w:tr></w:tbl><w:p/>`;
const open = async (properties: string) => {
	const document = await loadDocx(await wordTableBytes({ body: body(properties), grid: [] }));
	const table = document.model.blocks[0] as Table;
	const save = async (next: Table) => {
		const bytes = await document.save({ ...structuredClone(document.model), blocks: [next] });
		return tableProperties(bytes);
	};
	return { table, save };
};
const tableProperties = async (bytes: Uint8Array) =>
	/<w:tblPr>.*?<\/w:tblPr>/s.exec(
		await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string'),
	)![0];

describe('w:bidiVisual', () => {
	it('is read, kept, added and taken out', async () => {
		const { table, save } = await open('<w:bidiVisual/><w:tblW w:w="0" w:type="auto"/>');
		expect(table.rightToLeft).toBe(true);
		expect(await save(table)).toContain('<w:bidiVisual/><w:tblW');
		const { rightToLeft: _direction, ...plain } = table;
		expect(await save(plain)).not.toContain('bidiVisual');

		const other = await open('<w:bidiVisual w:val="0"/><w:tblW w:w="0" w:type="auto"/>');
		expect(other.table.rightToLeft).toBeUndefined();
		expect(await other.save({ ...other.table, rightToLeft: true })).toContain(
			'<w:bidiVisual/><w:tblW',
		);
	});

	it('is written for a new table', async () => {
		const model = createDocument();
		const paragraph = { type: 'paragraph' as const, id: 'p', runs: [{ text: 'x' }] };
		model.blocks = [
			{ type: 'table', id: 't', rightToLeft: true, rows: [[{ paragraphs: [paragraph] }]] },
			{ type: 'paragraph', id: 'end', runs: [] },
		];
		expect(await tableProperties(await saveDocx(model))).toContain('<w:bidiVisual');
	});

	it.each([
		['left', 'left'],
		['start', 'left'],
		['right', 'right'],
		['end', 'right'],
	])('w:jc %s keeps its meaning in the order of the rows', async (value, alignment) => {
		const { table } = await open(`<w:bidiVisual/><w:jc w:val="${value}"/>`);
		expect(table).toMatchObject({ alignment, justification: value });
	});
});

describe('a right-to-left table as an HTML table', () => {
	const side = (color: string) => ({ style: 'single', sizeEighthPoints: 8, color });
	const block = {
		type: 'table',
		id: 't',
		rightToLeft: true,
		indentTwips: 300,
		borders: { left: side('00FF00'), right: side('FF00FF') },
		rows: [[{ paragraphs: [] }, { paragraphs: [] }]],
	} as unknown as Table;

	it('draws the left border of the first cell at the right', () => {
		const [[first, last]] = tableCellViews(block) as [ReturnType<typeof tableCellViews>[0]];
		expect(tableCellStyle(first!.attrs)).toContain('border-right:1px solid #00FF00');
		expect(tableCellStyle(last!.attrs)).toContain('border-left:1px solid #FF00FF');
	});

	it('starts at the right, its indent counted from there', () => {
		const css = tableStyle(tableViewAttrs(block));
		expect(css).toContain('margin-left:auto');
		expect(css).toContain('margin-right:20px');
		const right = tableStyle(tableViewAttrs({ ...block, alignment: 'right' }));
		expect(right).not.toContain('margin-');
	});
});

describe('mirrorTable', () => {
	const row = {
		cells: [{ paragraphs: [], xPx: 10, widthPx: 20 }],
		gridBefore: 1,
		widthBeforePx: 10,
	};
	const table: LayoutTable = {
		kind: 'table',
		id: 't',
		widthPx: 30,
		rightToLeft: { startEdgePx: 0 },
		rows: [row, { cells: [{ paragraphs: [], xPx: 0, widthPx: 30, gridSpan: 2 }] }],
	};

	it('turns cells and gaps round once', () => {
		const mirrored = mirrorTable(table);
		expect(mirrored.rows[0]).toMatchObject({ gridAfter: 1, widthAfterPx: 10 });
		expect(mirrored.rows[0]!.gridBefore).toBeUndefined();
		expect(mirrored.rows[0]!.cells[0]).toMatchObject({ xPx: 0, widthPx: 20 });
		expect(mirrorTable(mirrored)).toBe(mirrored);
	});

	it('leaves other tables alone', () => {
		const { rightToLeft: _direction, ...plain } = table;
		expect(mirrorTable(plain)).toBe(plain);
	});
});
