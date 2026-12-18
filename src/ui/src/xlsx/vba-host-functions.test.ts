// @vitest-environment jsdom
import { expect, it, vi } from 'vitest';
import { VbaHostObjects, type VbaWireObject, type VbaWireValue } from 'ooxml-core/vba/run';
import { createWorkbook } from 'ooxml-core/xlsx';
import { EditorCore } from './editor-core';
import { workbookVbaHost } from './vba-host';

function setup(format?: 'xlam') {
	const element = document.createElement('div');
	document.body.append(element);
	const core = new EditorCore(element);
	const book = createWorkbook();
	if (format) book.format = format;
	core.setWorkbook(book);
	const enabled = vi.spyOn(core.vba, 'enabled', 'get').mockReturnValue(true);
	const objects = new VbaHostObjects();
	const app = workbookVbaHost(core, new AbortController().signal)(objects).globalObject!;
	const call = (obj: VbaWireObject, member: string, args: VbaWireValue[] = []) =>
		objects.dispatch({ op: 'get', object: obj.id!, member, args });
	return {
		book,
		core,
		session: core.session!,
		app,
		call,
		set: (obj: VbaWireObject, member: string, value: VbaWireValue) =>
			objects.dispatch({ op: 'let', object: obj.id!, member, args: [], value }),
		range: async (v: string) =>
			(await call(app, 'Range', [{ t: 'string', v }])) as VbaWireObject & { id: string },
		dispose() {
			enabled.mockRestore();
			objects.clear();
			core.setWorkbook(undefined);
			core.vba.destroy();
			element.remove();
		},
	};
}

const text = (v: string): VbaWireValue => ({ t: 'string', v });
const num = (v: number): VbaWireValue => ({ t: 'double', v });

it('reads the open workbook through the engine, blanks included, and sees earlier edits', async () => {
	const { session, app, call, range, dispose } = setup();
	try {
		session.setCellValue(0, 0, 0, 3);
		session.setCellValue(0, 1, 0, 9);
		const cells = await range('A1:A5');
		expect(await call(app, 'CountBlank', [cells])).toEqual({ t: 'double', v: 3 });
		session.setCellValue(0, 2, 0, 5);
		expect(await call(app, 'Large', [cells, num(1)])).toEqual({ t: 'double', v: 9 });
		expect(await call(app, 'CountBlank', [cells])).toEqual({ t: 'double', v: 2 });
	} finally {
		dispose();
	}
});

it('refuses an add-in workbook: no range reaches the engine, so no sheet name can be misread', async () => {
	const { session, call, app, dispose } = setup('xlam');
	try {
		session.setCellValue(0, 0, 0, 4);
		await expect(call(app, 'Range', [text('A1')])).rejects.toMatchObject({ number: 91 });
		await expect(call(app, 'Round', [num(4.4), num(0)])).resolves.toEqual({ t: 'double', v: 4 });
	} finally {
		dispose();
	}
});

it('refuses a range of a workbook that was replaced or closed, even if its sheet name is reused', async () => {
	const { core, session, app, call, range, dispose } = setup();
	try {
		session.setCellValue(0, 0, 0, 1);
		const held = await range('A1');
		const other = createWorkbook();
		core.setWorkbook(other);
		core.session!.setCellValue(0, 0, 0, 100);
		expect(other.sheets[0]!.name).toBe(core.workbook!.sheets[0]!.name);
		await expect(call(app, 'Round', [held, num(0)])).rejects.toMatchObject({ number: 1004 });
		core.setWorkbook(undefined);
		await expect(call(app, 'Round', [held, num(0)])).rejects.toMatchObject({ number: 1004 });
	} finally {
		dispose();
	}
});

it('answers WorksheetFunction.Text with the format code, as a formula does', async () => {
	const { app, call, dispose } = setup();
	try {
		expect(await call(app, 'Text', [num(1234.5), text('#,##0.00')])).toEqual({
			t: 'string',
			v: '1,234.50',
		});
	} finally {
		dispose();
	}
});

it('formats characters through the open workbook and undoes the change in one step', async () => {
	const { session, book, call, set, range, dispose } = setup();
	try {
		session.setCellValue(0, 0, 0, 'hello world');
		const chars = (await call(await range('A1'), 'Characters', [num(2), num(3)])) as VbaWireObject;
		const font = (await call(chars, 'Font')) as VbaWireObject;
		await set(font, 'Bold', { t: 'boolean', v: true });
		const cell = () => book.sheets[0]!.rows.get(0)?.get(0);
		expect(cell()?.richText?.map((run) => run.text)).toEqual(['h', 'ell', 'o world']);
		expect(cell()?.richText?.map((run) => !!run.font?.bold)).toEqual([false, true, false]);
		expect(await call(font, 'Bold')).toEqual({ t: 'boolean', v: true });
		expect(await call(chars, 'Text')).toEqual({ t: 'string', v: 'ell' });
		session.undo();
		expect(cell()?.richText).toBeUndefined();
		expect(cell()?.value).toBe('hello world');
		session.redo();
		expect(cell()?.richText).toHaveLength(3);
	} finally {
		dispose();
	}
});

it('formats characters under sheet protection by formatCells, not by the lock', async () => {
	const { book, session, call, set, range, dispose } = setup();
	try {
		session.setCellValue(0, 0, 0, 'hello');
		session.setCellValue(0, 0, 1, 'world');
		session.applyStyle(0, [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }], {
			protection: { locked: false },
		});
		const bold = async (address: string) => {
			const chars = (await call(await range(address), 'Characters', [
				num(1),
				num(2),
			])) as VbaWireObject;
			const font = (await call(chars, 'Font')) as VbaWireObject;
			return set(font, 'Bold', { t: 'boolean', v: true });
		};
		const runs = (col: number) => book.sheets[0]!.rows.get(0)?.get(col)?.richText;
		book.sheets[0]!.protection = { sheet: true, allow: [] } as never;
		await expect(bold('A1')).rejects.toMatchObject({ number: 1004 });
		await expect(bold('B1')).rejects.toMatchObject({ number: 1004 });
		expect(runs(0)).toBeUndefined();
		book.sheets[0]!.protection = { sheet: true, allow: ['formatCells'] } as never;
		await bold('B1');
		expect(runs(1)?.map((run) => run.text)).toEqual(['wo', 'rld']);
	} finally {
		dispose();
	}
});
