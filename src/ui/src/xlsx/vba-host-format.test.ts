// @vitest-environment jsdom
import { expect, it, vi } from 'vitest';
import { VbaHostObjects, type VbaWireObject, type VbaWireValue } from 'ooxml-core/vba/run';
import { createWorkbook, effectiveStyleId, getCell, parseRange, styleAt } from 'ooxml-core/xlsx';
import { EditorCore } from './editor-core';
import { workbookVbaHost } from './vba-host';

function setup() {
	const element = document.createElement('div');
	document.body.append(element);
	const core = new EditorCore(element);
	const book = createWorkbook();
	const sheet = book.sheets[0]!;
	core.setWorkbook(book);
	const enabled = vi.spyOn(core.vba, 'enabled', 'get').mockReturnValue(true);
	const session = core.session!;
	const abort = new AbortController();
	const objects = new VbaHostObjects();
	const app = workbookVbaHost(core, abort.signal)(objects).globalObject!;
	const get = (obj: VbaWireObject, member: string, args: VbaWireValue[] = []) =>
		objects.dispatch({ op: 'get', object: obj.id!, member, args });
	const handle = async (obj: VbaWireObject, member: string, args?: VbaWireValue[]) => {
		const value = await get(obj, member, args);
		if (value?.t !== 'object' || !value.id) throw new Error('Expected ' + member + ' object');
		return value;
	};
	return {
		abort,
		book,
		sheet,
		core,
		session,
		get,
		handle,
		range: (v: string) => handle(app, 'Range', [{ t: 'string', v }]),
		style: (col: number) => styleAt(book, effectiveStyleId(sheet, 0, col)),
		set: (obj: VbaWireObject, member: string, value: VbaWireValue) =>
			objects.dispatch({ op: 'let', object: obj.id!, member, args: [], value }),
		clear: (obj: VbaWireObject) =>
			objects.dispatch({ op: 'call', object: obj.id!, member: 'ClearFormats', args: [] }),
		dispose() {
			enabled.mockRestore();
			objects.clear();
			core.setWorkbook(undefined);
			core.vba.destroy();
			element.remove();
		},
	};
}

it('uses the workbook style table, keeps values and undoes each multi-area format as one edit', async () => {
	const { sheet, core, session, get, handle, range, style, set, clear, dispose } = setup();
	const change = vi.spyOn(core.vba, 'worksheetEvent');
	try {
		session.setCellValue(0, 0, 0, 42);
		session.setCellInput(0, 0, 2, '=A1+1');
		change.mockClear();
		const cells = await range('A1,C1');
		const font = await handle(cells, 'Font');
		const fill = await handle(cells, 'Interior');
		await set(font, 'Bold', { t: 'boolean', v: true });
		expect([style(0).font.bold, style(1).font.bold, style(2).font.bold]).toEqual([
			true,
			undefined,
			true,
		]);
		session.undo();
		expect(await get(font, 'Bold')).toEqual({ t: 'boolean', v: false });
		session.redo();
		expect(await get(font, 'Bold')).toEqual({ t: 'boolean', v: true });
		await set(cells, 'WrapText', { t: 'boolean', v: true });
		await set(fill, 'Color', { t: 'long', v: 0x3344ff });
		await set(font, 'Name', { t: 'string', v: 'Arial' });
		expect(style(0).font.scheme).toBeUndefined();
		expect(style(2).alignment?.wrapText).toBe(true);
		expect(style(0).fill).toMatchObject({ pattern: 'solid', fgColor: { rgb: 'FFFF4433' } });
		await clear(cells);
		expect([style(0), style(2)]).toEqual([style(1), style(1)]);
		expect(getCell(sheet, 0, 0)?.value).toBe(42);
		expect(getCell(sheet, 0, 2)?.formula).toBe('A1+1');
		session.undo();
		expect(await get(font, 'Name')).toEqual({ t: 'string', v: 'Arial' });
		expect(await get(fill, 'Color')).toEqual({ t: 'double', v: 0x3344ff });
		expect(change).not.toHaveBeenCalled();
	} finally {
		change.mockRestore();
		dispose();
	}
});

it('checks protection, read-only state and consent on each access to retained objects', async () => {
	const { sheet, core, abort, get, handle, range, style, set, clear, dispose } = setup();
	try {
		const cell = await range('A1');
		const font = await handle(cell, 'Font');
		const write = () => set(font, 'Italic', { t: 'boolean', v: true });
		sheet.protection = { sheet: true };
		await expect(write()).rejects.toMatchObject({ number: 1004 });
		await expect(clear(cell)).rejects.toMatchObject({ number: 1004 });
		sheet.protection.allow = ['formatCells'];
		await write();
		expect(style(0).font.italic).toBe(true);
		core.setReadOnly(true);
		await expect(clear(cell)).rejects.toMatchObject({ number: 1004 });
		core.setReadOnly(false);
		abort.abort();
		await expect(write()).rejects.toMatchObject({ number: 1004 });
		await expect(get(font, 'Italic')).rejects.toMatchObject({ number: 1004 });
		expect(style(0).font.italic).toBe(true);
	} finally {
		dispose();
	}
});

it('rolls back an entire ClearFormats operation on a partial merge', async () => {
	const { session, sheet, range, style, clear, dispose } = setup();
	try {
		session.merge(0, parseRange('C1:D1')!, 'merge');
		session.applyStyle(0, [parseRange('A1')!], { numFmt: '0.00' });
		await expect(clear(await range('A1,C1'))).rejects.toMatchObject({ number: 1004 });
		expect(style(0).numFmt).toBe('0.00');
		expect(sheet.merges).toHaveLength(1);
		await clear(await range('A1,C1:D1'));
		expect(sheet.merges).toHaveLength(0);
		expect(style(0).numFmt).toBe('General');
		session.undo();
		expect(sheet.merges).toHaveLength(1);
		expect(style(0).numFmt).toBe('0.00');
	} finally {
		dispose();
	}
});
