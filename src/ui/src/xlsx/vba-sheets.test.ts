// @vitest-environment jsdom
// Sheets a macro adds while it runs, and the events that ask before the editor acts.
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createVbaProjectModel } from 'ooxml-core/vba';
import { createWorkbook, getCell, loadXlsx, parseRange, saveXlsx } from 'ooxml-core/xlsx';
import * as sandbox from '../vba/host/index';
import { testVbaWorker } from '../vba/__fixtures__/worker';
import { VBA_TRUST_EVENTS } from '../vba';
import { runFileCommand } from './editor-files';
import { mountGrid } from './grid/index';
import { shellFixture } from './test-support/shell';

const cleanup: (() => void)[] = [];
afterEach(() => {
	for (const stop of cleanup.splice(0)) stop();
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

async function mount(modules: { ThisWorkbook?: string; Sheet1?: string; Module1?: string }) {
	vi.spyOn(sandbox, 'createVbaSandboxChannel').mockImplementation(async () => testVbaWorker());
	const project = createVbaProjectModel('excel');
	if (modules.Module1) project.addModule('standard', { name: 'Module1' });
	for (const [name, source] of Object.entries(modules)) project.setModuleCode(name, source);
	const book = createWorkbook({ sheets: ['Sheet1'] });
	book.sheets[0]!.codeName = 'Sheet1';
	book.codeName = 'ThisWorkbook';
	const loaded = await loadXlsx(await saveXlsx(book, { vbaProject: project.toBytes() }));
	const { core, host } = shellFixture(null);
	cleanup.push(() => core.vba.destroy());
	core.vbaNotices = document.createElement('div');
	host.shadowRoot!.append(core.vbaNotices);
	core.fileName = 'Book.xlsm';
	core.setWorkbook(loaded);
	const trust = () => core.vbaNotices!.querySelector('office-ui-vba-trust-bar');
	await expect.poll(trust).not.toBeNull();
	trust()!.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
	const save = vi.fn(async (_bytes: Uint8Array) => undefined);
	core.storage = { save };
	return {
		core,
		save,
		loaded,
		names: () => loaded.sheets.map((sheet) => sheet.name),
		value: (row: number, col: number, name = 'Sheet1') =>
			getCell(
				loaded.sheets.find((sheet) => sheet.name === name)!,
				row,
				col,
			)?.value,
	};
}

describe('a macro that changes the sheets', () => {
	it('goes on after it added, copied and deleted sheets', async () => {
		const { core, names, value } = await mount({
			Module1: `Public Sub Build()
Sheets.Add(After:=Sheets(Sheets.Count)).Name = "Report"
Range("A1").Value = "made"
Sheets("Sheet1").Copy Before:=Sheets(1)
ActiveSheet.Delete
Sheets("Sheet1").Range("B1").Value = Sheets.Count
End Sub
Public Sub Again()
Sheets("Report").Range("A2").Value = Sheets.Count
End Sub`,
		});
		expect(core.vba.runAssignedMacro('Module1.Build')).toBe(true);
		await core.vba.whenIdle();
		expect(names()).toEqual(['Sheet1', 'Report']);
		expect([value(0, 0, 'Report'), value(0, 1)]).toEqual(['made', 2]);
		// The project knows the new sheet, and runs again. (Another Build would stop at the name
		// that is taken, and wait for the user to close the message.)
		expect(core.vba.runAssignedMacro('Module1.Again')).toBe(true);
		await core.vba.whenIdle();
		expect(core.vba.runs).toBe(2);
		expect(value(1, 0, 'Report')).toBe(2);
	});

	it('does not cancel the save whose BeforeSave handler added a sheet', async () => {
		const { core, save, value } = await mount({
			ThisWorkbook: `Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
If Sheets.Count = 1 Then Sheets.Add(After:=Sheets(1)).Name = "Log"
End Sub
Private Sub Workbook_AfterSave(ByVal Success As Boolean)
Sheets("Sheet1").Range("A1").Value = Success
End Sub`,
		});
		await runFileCommand(core, 'save', undefined);
		expect(save).toHaveBeenCalledOnce();
		const saved = await loadXlsx(save.mock.calls[0]![0]);
		expect(saved.sheets.map((sheet) => sheet.name)).toEqual(['Sheet1', 'Log']);
		expect(value(0, 0)).toBe(true);
	});

	it('hears of a sheet the user inserts, and not of one the user copies', async () => {
		const { core, value } = await mount({
			ThisWorkbook: `Private Sub Workbook_NewSheet(ByVal Sh As Object)
Sheets("Sheet1").Range("A1").Value = Sheets("Sheet1").Range("A1").Value & Sh.Name & ";"
End Sub`,
		});
		core.session!.addSheet('Mine', 1);
		await expect.poll(() => value(0, 0)).toBe('Mine;');
		core.session!.duplicateSheet(0);
		await core.vba.whenIdle();
		expect(value(0, 0)).toBe('Mine;');
	});
});

describe('Calculate', () => {
	it('comes before Change for an edit and not for a format', async () => {
		const { core, value } = await mount({
			Sheet1: `Private Sub Log(ByVal what As String)
Application.EnableEvents = False
Range("D1").Value = Range("D1").Value & what
Application.EnableEvents = True
End Sub
Private Sub Worksheet_Calculate()
Log "calculate;"
End Sub
Private Sub Worksheet_Change(ByVal Target As Range)
Log Target.Address(False, False) & ";"
End Sub`,
		});
		core.session!.setCellInput(0, 0, 1, '=A1+1');
		await expect.poll(() => value(0, 3)).toBe('calculate;B1;');
		core.session!.applyStyle(0, [parseRange('A1')!], { font: { bold: true } });
		core.session!.setCellInput(0, 8, 8, '5');
		await expect.poll(() => value(0, 3)).toBe('calculate;B1;I9;');
	});

	it('stays quiet for sheets and sizes, and is raised when rows hide or cells move', async () => {
		const { core, value } = await mount({
			Sheet1: `Private Sub Worksheet_Calculate()
Application.EnableEvents = False
Sheets("Sheet1").Range("D1").Value = Sheets("Sheet1").Range("D1").Value + 1
Application.EnableEvents = True
End Sub`,
		});
		core.session!.setCellInput(0, 0, 1, '=A1+1');
		await expect.poll(() => value(0, 3)).toBe(1);
		core.session!.addSheet('Mine', 1);
		core.session!.setColumnWidth(0, [0], 20);
		core.session!.setRowHeight(0, [2], 30);
		core.session!.setHidden(0, 'col', [6], true);
		core.session!.merge(0, parseRange('F1:F2')!, 'merge');
		await core.vba.whenIdle();
		expect(value(0, 3)).toBe(1);
		core.session!.insertRows(0, 5, 1);
		await expect.poll(() => value(0, 3)).toBe(2);
		core.session!.setAutoFilter(0, parseRange('A1:B3')!);
		core.session!.filterColumn(0, 0, ['x']);
		await expect.poll(() => value(0, 3)).toBe(3);
		core.session!.setHidden(0, 'row', [6], true);
		await expect.poll(() => value(0, 3)).toBe(4);
	});
});

describe('BeforeDoubleClick and BeforeRightClick', () => {
	const sheet = `Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
Range("H1").Value = Target.Address
Cancel = Target.Row = 1
End Sub`;
	const ask = (core: { ctx: Awaited<ReturnType<typeof mount>>['core']['ctx'] }, ref: string) =>
		core.ctx.askMacros!('BeforeDoubleClick', [parseRange(ref)!]);

	it('asks the handler, which can cancel, one question at a time', async () => {
		const { core, value } = await mount({ Sheet1: sheet });
		const first = ask(core, 'A1');
		expect(await ask(core, 'A2')).toBe(false);
		expect(await first).toBe(false);
		expect(value(0, 7)).toBe('$A$1');
		expect(await ask(core, 'A2')).toBe(true);
		core.vbaApplication.enableEvents = false;
		expect(await ask(core, 'A1')).toBe(true);
	});

	it('answers at once without a handler, for a reader and in a workbook without consent', async () => {
		const { core } = await mount({ Sheet1: sheet });
		expect(core.ctx.askMacros!('BeforeRightClick', [parseRange('A1')!])).toBeUndefined();
		core.readOnly = true;
		expect(ask(core, 'A1')).toBeUndefined();
		core.readOnly = false;
		core.host.setAttribute('disable-macros', '');
		expect(ask(core, 'A1')).toBeUndefined();
	});

	it('never asks for a click that a script made up', async () => {
		const { core } = await mount({ Sheet1: sheet });
		const container = document.createElement('div');
		core.host.shadowRoot!.append(container);
		cleanup.push(mountGrid(core.ctx, container));
		const asked = vi.spyOn(core.ctx, 'askMacros');
		const view = container.querySelector('.xg-q-main')!;
		for (const type of ['dblclick', 'contextmenu'])
			view.dispatchEvent(
				new MouseEvent(type, { bubbles: true, cancelable: true, clientX: 90, clientY: 60 }),
			);
		expect(asked).not.toHaveBeenCalled();
	});
});
