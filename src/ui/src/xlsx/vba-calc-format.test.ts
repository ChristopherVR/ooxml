// @vitest-environment jsdom
import { testVbaWorker } from '../vba/__fixtures__/worker';
import { expect, it, vi } from 'vitest';
import { plainBasicModule, VbaRunner, VbaHostObjects } from 'ooxml-core/vba/run';
import { effectiveStyleId, getCell, styleAt } from 'ooxml-core/xlsx';
import { loadOds, saveOds } from 'ooxml-core/xlsx/ods';
import { buildBasicWorkbook } from '../../../core/vba/test-support/basic-package';
import { EditorCore } from './editor-core';
import { workbookVbaHost } from './vba-host';

async function setup() {
	const element = document.createElement('div');
	document.body.append(element);
	const core = new EditorCore(element);
	const book = await loadOds(await buildBasicWorkbook());
	const sheet = book.sheets[0]!;
	core.setWorkbook(book);
	const enabled = vi.spyOn(core.vba, 'enabled', 'get').mockReturnValue(true);
	const abort = new AbortController();
	const objects = new VbaHostObjects();
	const host = workbookVbaHost(core, abort.signal, true)(objects);
	const runner = new VbaRunner({ objects, start: testVbaWorker });
	const source = `Sub Paint()
Dim cells As Object
cells = ThisComponent.Sheets.getByIndex(0).getCellRangeByName("A1:B1")
cells.CharFontName = "Georgia"
cells.CharHeight = 14.25
cells.CharWeight = com.sun.star.awt.FontWeight.BOLD
cells.CharPosture = com.sun.star.awt.FontSlant.ITALIC
cells.IsTextWrapped = True
cells.CharColor = &HABCDEF
cells.CellBackColor = &H123456
End Sub`;
	expect(
		(await runner.load({ ...host, modules: [plainBasicModule('Tools', source)] })).diagnostics,
	).toEqual([]);
	return {
		core,
		book,
		sheet,
		abort,
		enabled,
		paint: () => runner.run('Tools.Paint'),
		dispose() {
			runner.dispose();
			enabled.mockRestore();
			core.setWorkbook(undefined);
			core.vba.destroy();
			element.remove();
		},
	};
}

it('formats a real Calc range, preserves formulas, undoes the whole fill and reopens the ODS copy', async () => {
	const { core, book, sheet, paint, dispose } = await setup();
	const session = core.session!;
	const changes = vi.spyOn(core.vba, 'worksheetEvent');
	try {
		session.setCellValue(0, 0, 0, 42);
		session.setCellInput(0, 0, 1, '=A1+1');
		changes.mockClear();
		expect(await paint()).toMatchObject({ ok: true });
		const expected = {
			font: { name: 'Georgia', size: 14.25, bold: true, italic: true, color: { rgb: 'FFABCDEF' } },
			fill: { pattern: 'solid', fgColor: { rgb: 'FF123456' } },
			alignment: { wrapText: true },
		};
		for (const col of [0, 1])
			expect(styleAt(book, effectiveStyleId(sheet, 0, col))).toMatchObject(expected);
		session.undo();
		for (const col of [0, 1])
			expect(styleAt(book, effectiveStyleId(sheet, 0, col)).fill).toMatchObject({
				pattern: 'none',
			});
		session.redo();
		expect(changes).not.toHaveBeenCalled();
		const copy = await loadOds(await saveOds(book));
		const restored = copy.sheets[0]!;
		expect(getCell(restored, 0, 0)?.value).toBe(42);
		expect(getCell(restored, 0, 1)?.formula).toBe('A1+1');
		for (const col of [0, 1])
			expect(styleAt(copy, effectiveStyleId(restored, 0, col))).toMatchObject(expected);
	} finally {
		changes.mockRestore();
		dispose();
	}
});

it('rechecks protection, consent, read-only mode and cancellation before each style write', async () => {
	const { core, book, sheet, enabled, abort, paint, dispose } = await setup();
	try {
		const initial = book.styles.length;
		sheet.protection = { sheet: true };
		expect(await paint()).toMatchObject({ ok: false, error: { number: 1004 } });
		sheet.protection.allow = ['formatCells'];
		core.setReadOnly(true);
		expect(await paint()).toMatchObject({ ok: false });
		core.setReadOnly(false);
		enabled.mockReturnValue(false);
		expect(await paint()).toMatchObject({ ok: false });
		enabled.mockReturnValue(true);
		expect(book.styles.length).toBe(initial);
		expect(await paint()).toMatchObject({ ok: true });
		abort.abort();
		expect(await paint()).toMatchObject({ ok: false });
	} finally {
		dispose();
	}
});
