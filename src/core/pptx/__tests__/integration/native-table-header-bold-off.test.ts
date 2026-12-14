import { readFile } from 'node:fs/promises';

import { expect, it } from 'vitest';

import {
	setTableElementCellSegments,
	tableCellSegments,
} from '../../editor/render/table-cell-rich-text';
import { tableCellSourceXml } from '../../editor/render/table-cell-source';
import { PptxHandler } from '../../index';
import type { TablePptxElement } from '../../core/types';

function tableBoldValues(table: TablePptxElement | undefined) {
	return table?.tableData?.rows.flatMap((row) => row.cells.map((cell) => cell.textRuns?.[0]?.bold));
}

it('keeps explicit Bold Off separate from inherited formatting in a native table', async () => {
	const url = new URL('./fixtures/native-table-header-bold-off.pptx', import.meta.url);
	const fixture = new Uint8Array(await readFile(url)).buffer;
	const writer = new PptxHandler();
	const reader = new PptxHandler();
	try {
		const deck = await writer.load(fixture);
		const slide = deck.slides[0];
		if (!slide) throw new Error('Missing native slide');
		const table = slide.elements.find((element) => element.type === 'table');
		const first = table?.tableData?.rows[0]?.cells[0];
		if (!table || !first) throw new Error('Missing native table cell');

		expect(tableBoldValues(table)).toStrictEqual([false, undefined, true, undefined]);
		const segments = tableCellSegments(first, tableCellSourceXml(table, 0, 0));
		const run = segments[0];
		if (!run) throw new Error('Missing native table run');
		expect(run.style?.bold).toBe(false);
		run.text = 'Edited Explicit Off';
		slide.elements = slide.elements.map((element) =>
			element === table ? setTableElementCellSegments(table, 0, 0, segments) : element,
		);
		slide.isDirty = true;

		const restored = await reader.load(await writer.save(deck.slides));
		const savedTable = restored.slides[0]?.elements.find((element) => element.type === 'table');
		expect(tableBoldValues(savedTable)).toStrictEqual([false, undefined, true, undefined]);
		expect(
			savedTable?.tableData?.rows.flatMap((row) => row.cells.map((cell) => cell.text)),
		).toStrictEqual(['Edited Explicit Off', 'Inherits Header', 'Explicit On', 'Inherits Body']);
	} finally {
		writer.dispose();
		reader.dispose();
	}
});
