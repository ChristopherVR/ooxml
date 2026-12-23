// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import * as Y from 'yjs';
import { createEditSession, createWorkbook, loadXlsx } from 'ooxml-core/xlsx';
import { readSharedWorkbook, writeSharedWorkbook } from 'ooxml-core/xlsx/collab';
import { excelPackage, saveBytes } from './editor-files';
import { shellFixture } from './test-support/shell';

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

it('names a report that was left out after every save, not for a recovery copy', async () => {
	const edit = createEditSession(createWorkbook({ sheets: ['Data', 'Summary'] }));
	['Kind', 'Sum', 'Fruit', '3'].forEach((text, n) =>
		edit.setCellInput(0, Math.floor(n / 2), n % 2, text),
	);
	const report = edit.createPivotTable(
		1,
		{ row: 0, col: 0 },
		{ source: 'Data!A1:B2', rowField: 'Kind', valueField: 'Sum' },
	);
	const doc = new Y.Doc();
	writeSharedWorkbook(doc, edit.workbook);
	const workbook = readSharedWorkbook(doc);
	workbook.sheets[1]!.pivotTables![0]!.rowField = 'Nowhere';
	const { core } = shellFixture(workbook);
	const toast = vi.fn();
	core.shell = { toast, render: () => undefined } as unknown as NonNullable<typeof core.shell>;
	const copy = await loadXlsx(await excelPackage(core, workbook, undefined, true));
	expect(copy.sheets[1]!.pivotTables ?? []).toEqual([]);
	expect(toast).not.toHaveBeenCalled();
	for (const save of [1, 2]) {
		await saveBytes(core);
		expect(toast).toHaveBeenCalledTimes(save);
		expect(toast).toHaveBeenLastCalledWith(expect.stringContaining(report), 'warning');
	}
});
