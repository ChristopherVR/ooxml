// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { createVbaProjectModel } from 'ooxml-core/vba';
import { createWorkbook, getCell, saveXlsx, loadXlsx } from 'ooxml-core/xlsx';
import * as sandbox from '../vba/host/index';
import { testVbaWorker } from '../vba/__fixtures__/worker';
import { VBA_TRUST_EVENTS } from '../vba';
import { isSaving, runFileCommand, saveBytes, excelPackage } from './editor-files';
import { shellFixture } from './test-support/shell';

const cleanup: (() => void)[] = [];
afterEach(() => {
	for (const stop of cleanup.splice(0)) stop();
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const handlers = `Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
 Range("A1").Value2 = SaveAsUI
 If Range("A2").Value2 = "Block" Then Cancel = True
End Sub
Private Sub Workbook_AfterSave(ByVal Success As Boolean)
 Range("B1").Value2 = Success
 Range("C1").Value2 = ThisWorkbook.Name
End Sub
Private Sub Workbook_BeforeClose(Cancel As Boolean)
 Cancel = True
End Sub`;

async function mount(source = handlers) {
	const started = vi
		.spyOn(sandbox, 'createVbaSandboxChannel')
		.mockImplementation(async () => testVbaWorker());
	const project = createVbaProjectModel('excel');
	project.setModuleCode('ThisWorkbook', source);
	const book = createWorkbook({ sheets: ['Sheet1'] });
	book.sheets[0]!.codeName = 'Sheet1';
	book.codeName = 'ThisWorkbook';
	const loaded = await loadXlsx(await saveXlsx(book, { vbaProject: project.toBytes() }));
	const { core, host, events } = shellFixture(null);
	cleanup.push(() => core.vba.destroy());
	core.vbaNotices = document.createElement('div');
	host.shadowRoot!.append(core.vbaNotices);
	core.fileName = 'Book.xlsm';
	core.setWorkbook(loaded);
	const trust = () => core.vbaNotices!.querySelector('office-ui-vba-trust-bar');
	await expect.poll(trust).not.toBeNull();
	const enable = () => trust()!.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
	const save = vi.fn(async (_bytes: Uint8Array) => undefined);
	core.storage = { save };
	const value = (column: number) => getCell(loaded.sheets[0]!, 0, column)?.value;
	return { core, events, started, enable, save, value, loaded };
}

it('runs no save events for disabled macros, serialization or recovery', async () => {
	const { core, started, enable, save, loaded } = await mount();
	await runFileCommand(core, 'save', undefined);
	expect(save).toHaveBeenCalledOnce();
	enable();
	await saveBytes(core);
	await excelPackage(core, loaded, undefined, true);
	expect(started).not.toHaveBeenCalled();
});

it('honors Cancel before storage, acknowledgment and a close prompt', async () => {
	const { core, started, enable, save, loaded, value } = await mount();
	enable();
	core.session!.setCellInput(0, 1, 0, 'Block');
	await runFileCommand(core, 'save', undefined);
	expect(started).toHaveBeenCalledOnce();
	expect(save).not.toHaveBeenCalled();
	expect(isSaving(core)).toBe(false);
	expect(core.dirty.dirty).toBe(true);
	expect(value(0)).toBe(false);
	expect(value(1)).toBeUndefined();
	await runFileCommand(core, 'close', undefined);
	expect(core.workbook).toBe(loaded);
	expect(core.dirty.dirty).toBe(true);
});

it('separates a successful Save As from later edits and shows the saved name to AfterSave', async () => {
	const { core, enable, save, value } = await mount();
	enable();
	await runFileCommand(core, 'saveAs', 'Report.xlsm');
	expect(save).toHaveBeenCalledOnce();
	const saved = await loadXlsx(save.mock.calls[0]![0]);
	expect(getCell(saved.sheets[0]!, 0, 0)?.value).toBe(true);
	expect(getCell(saved.sheets[0]!, 0, 1)?.value).toBeUndefined();
	expect(core.fileName).toBe('Report.xlsm');
	expect(value(1)).toBe(true);
	expect(value(2)).toBe('Report.xlsm');
	expect(core.dirty.dirty).toBe(true);
});

it('reports storage rejection to AfterSave and keeps the unsaved name', async () => {
	const { core, enable, save, value, events } = await mount();
	enable();
	save.mockRejectedValueOnce(new Error('Failed to write'));
	await runFileCommand(core, 'saveAs', 'Report.xlsm');
	expect(value(0)).toBe(true);
	expect(value(1)).toBe(false);
	expect(value(2)).toBe('Book.xlsm');
	expect(core.dirty.dirty).toBe(true);
	expect(events.filter((x) => x.type === 'workbook-error')).toHaveLength(1);
});

it('does not enter an old session when storage resolves after replacement', async () => {
	const { core, enable, save, value } = await mount();
	enable();
	const replacement = createWorkbook();
	save.mockImplementationOnce(async () => {
		core.setWorkbook(replacement);
		return undefined;
	});
	await runFileCommand(core, 'save', undefined);
	expect(value(0)).toBe(false);
	expect(value(1)).toBeUndefined();
	expect(core.workbook).toBe(replacement);
	expect(getCell(replacement.sheets[0]!, 0, 1)).toBeUndefined();
	expect(isSaving(core)).toBe(false);
});

it('lets the save proceed but suppresses AfterSave if the handler disables events', async () => {
	const { core, enable, save, value } = await mount(
		handlers.replace('If Range("A2")', 'Application.EnableEvents = False\n If Range("A2")'),
	);
	enable();
	await runFileCommand(core, 'save', undefined);
	expect(value(0)).toBe(false);
	expect(save).toHaveBeenCalledOnce();
	expect(value(1)).toBeUndefined();
	expect(core.dirty.dirty).toBe(false);
});
