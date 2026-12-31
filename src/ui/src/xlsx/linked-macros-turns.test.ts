// @vitest-environment jsdom
// One macro at a time across the open workbook and its linked ones, and saves that wait for them.
import type { DocumentStorage } from 'ooxml-core/embedding';
import { createWorkbook, getCell, loadXlsx } from 'ooxml-core/xlsx';
import { loadWorkbook } from 'ooxml-core/xlsx/load';
import { afterEach, expect, it, vi } from 'vitest';
import { VBA_MACROS_EVENTS, type OfficeUiVbaMacrosDialog } from '../vba';
import {
	downloadWorkbook,
	excelPackage,
	isSaving,
	runFileCommand,
	saveBlob,
	saveBytes,
} from './editor-files';
import { watchUse } from './live-busy';
import { saveByItself, workbookSnapshot } from './live-save';
import {
	linkTo,
	mountLinked as mount,
	releaseLinked,
	type LinkedFixture,
} from './__fixtures__/linked-macros';

const SLOW = { timeout: 10_000 };

const urls = { create: URL.createObjectURL, revoke: URL.revokeObjectURL };
afterEach(() => {
	Object.assign(URL, { createObjectURL: urls.create, revokeObjectURL: urls.revoke });
	releaseLinked();
});

const pause = () => new Promise((resolve) => setTimeout(resolve, 30));

/** Writes A1, waits for its message box, then writes B1. */
const TWO_STEPS = `Public Sub Mark()
 Range("A1").Value2 = "first"
 MsgBox "Wait"
 Range("B1").Value2 = "second"
End Sub`;

const enabled = async (options: Parameters<typeof mount>[0] = {}) => {
	const t = await mount({ linked: { Module1: TWO_STEPS }, ...options });
	if (options.caller) {
		await expect.poll(() => t.bar()).toBeDefined();
		t.enable();
		await t.idle();
	}
	await t.openLinked();
	t.enable('Tools.xlsm');
	await t.idle();
	return t;
};
const halfWay = async (options: Parameters<typeof mount>[0] = {}) => {
	const t = await enabled(options);
	t.run()!();
	await expect.poll(t.ok, SLOW).toBeTruthy();
	expect([t.value(0), t.value(1)]).toEqual(['first', null]);
	return t;
};

/** The bytes a download starts with. */
function downloads(): Blob[] {
	const blobs: Blob[] = [];
	Object.assign(URL, {
		createObjectURL: (blob: Blob) => 'blob:' + blobs.push(blob),
		revokeObjectURL: () => undefined,
	});
	vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => undefined);
	return blobs;
}
const bytesOf = (blob: Blob) =>
	new Promise<Uint8Array>((resolve, reject) => {
		const reader = new FileReader();
		reader.onload = () => resolve(new Uint8Array(reader.result as ArrayBuffer));
		reader.onerror = () => reject(reader.error);
		reader.readAsArrayBuffer(blob);
	});

type Write = (t: LinkedFixture) => Promise<Uint8Array | undefined>;
const stored =
	(save: (t: LinkedFixture, storage: DocumentStorage) => Promise<unknown>): Write =>
	async (t) => {
		let bytes: Uint8Array | undefined;
		const storage: DocumentStorage = { save: async (saved) => void (bytes = saved) };
		t.core.storage = storage;
		await save(t, storage);
		return bytes;
	};
const downloaded =
	(save: (t: LinkedFixture) => Promise<unknown>): Write =>
	async (t) => {
		const blobs = downloads();
		await save(t);
		return blobs[0] && bytesOf(blobs[0]);
	};
async function confirm(t: LinkedFixture) {
	const button = () =>
		t.host
			.shadowRoot!.querySelector('office-ui-message-dialog')
			?.shadowRoot?.querySelector<HTMLElement>('button.confirm');
	await expect.poll(button, SLOW).toBeTruthy();
	button()!.click();
}
/** A CSV file keeps no macros, which is asked about first. */
async function exportCsv(t: LinkedFixture) {
	const exported = runFileCommand(t.core, 'exportCsv', undefined);
	await confirm(t);
	return exported;
}
const WRITES: [string, Write][] = [
	['Save', stored((t) => runFileCommand(t.core, 'save', undefined))],
	['Save As', stored((t) => runFileCommand(t.core, 'saveAs', 'Report.xlsm'))],
	['a downloaded Save', downloaded((t) => runFileCommand(t.core, 'save', undefined))],
	['Export', downloaded((t) => runFileCommand(t.core, 'export', undefined))],
	['Export as CSV', downloaded(exportCsv)],
	['download()', downloaded((t) => downloadWorkbook(t.core))],
	['save() of the host', async (t) => bytesOf(await saveBlob(t.core))],
	['saveBytes() of the host', (t) => saveBytes(t.core)],
	['saveBytes() of the host as .ods', (t) => saveBytes(t.core, 'ods')],
	['a version for live changes', (t) => workbookSnapshot(t.core)],
	['the recovery copy', (t) => excelPackage(t.core, t.workbook, undefined, true)],
];

async function cells(bytes: Uint8Array | undefined) {
	const sheet = (await loadWorkbook(bytes!)).sheets[0]!;
	return [0, 1].map((column) => getCell(sheet, 0, column)?.value ?? null);
}

it.each(WRITES)('%s waits for a linked macro that runs', async (_name, write) => {
	const t = await halfWay({ caller: { Module1: TWO_STEPS } });
	const settled = vi.fn();
	const written = write(t);
	void written.then(settled, settled);
	await pause();
	expect(settled).not.toHaveBeenCalled();
	t.ok()!.click();
	expect(await cells(await written)).toEqual(['first', 'second']);
	expect(isSaving(t.core)).toBe(false);
});

it.each(WRITES)('%s waits for a macro of the workbook itself', async (_name, write) => {
	const t = await mount({ caller: { Module1: TWO_STEPS } });
	await expect.poll(() => t.bar()).toBeDefined();
	t.enable();
	await t.idle();
	expect(t.core.ctx.runAssignedMacro!('Mark')).toBe(true);
	await expect.poll(t.ok, SLOW).toBeTruthy();
	const written = write(t);
	await pause();
	t.ok()!.click();
	expect(await cells(await written)).toEqual(['first', 'second']);
});

it('waits with the automatic save too', async () => {
	const t = await halfWay();
	t.core.fileName = 'Budget.xlsx';
	const save = stored((_, storage) => saveByItself(t.core, storage, async () => true));
	const bytes = save(t);
	await pause();
	t.ok()!.click();
	expect(await cells(await bytes)).toEqual(['first', 'second']);
	expect(t.core.dirty.dirty).toBe(true);
});

it('writes again when a macro ran while the file was being written', async () => {
	const t = await enabled();
	const written = saveBytes(t.core);
	t.run()!();
	await expect.poll(t.ok, SLOW).toBeTruthy();
	await pause();
	t.ok()!.click();
	expect(await cells(await written)).toEqual(['first', 'second']);
});

it('stores nothing when the workbook is replaced while a save waits', async () => {
	const t = await halfWay();
	const save = vi.fn(async () => undefined);
	t.core.storage = { save };
	const saving = runFileCommand(t.core, 'save', undefined);
	const bytes = saveBytes(t.core);
	const failed = expect(bytes).rejects.toThrow('The workbook changed during save.');
	await pause();
	t.core.setWorkbook(createWorkbook());
	await failed;
	await saving;
	expect(save).not.toHaveBeenCalled();
	expect(isSaving(t.core)).toBe(false);
});

it('does not save or show other versions by itself while a linked macro runs', async () => {
	const t = await enabled({ linked: { Module1: 'Public Sub Mark()\nEnd Sub' } });
	const use = watchUse(t.core);
	expect(use.isBusy()).toBe(false);
	t.run()!();
	expect(use.isBusy()).toBe(true);
	await t.idle();
	expect(use.isBusy()).toBe(false);
	use.stop();
});

const SAVE_HANDLERS = `Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
 Range("C1").Value2 = "before " & Range("B1").Value2
End Sub
Private Sub Workbook_BeforeClose(Cancel As Boolean)
 Range("D1").Value2 = "close " & Range("B1").Value2
 Cancel = True
End Sub`;

it('runs the save handlers of the workbook after the linked macro, with a close waiting too', async () => {
	const t = await halfWay({ caller: { ThisWorkbook: SAVE_HANDLERS } });
	const save = vi.fn(async (_bytes: Uint8Array) => undefined);
	t.core.storage = { save };
	const saving = runFileCommand(t.core, 'save', undefined);
	const closing = runFileCommand(t.core, 'close', undefined);
	await pause();
	expect(save).not.toHaveBeenCalled();
	expect([t.value(2), t.value(3)]).toEqual([null, null]);
	t.ok()!.click();
	await saving;
	const sheet = (await loadXlsx(save.mock.calls[0]![0])).sheets[0]!;
	expect(getCell(sheet, 0, 2)?.value).toBe('before second');
	await closing;
	expect(t.value(3)).toBe('close second');
	expect(t.core.workbook).toBe(t.workbook);
});

it('closes a workbook without handlers once the linked macro has ended', async () => {
	const t = await halfWay();
	const closing = runFileCommand(t.core, 'close', undefined);
	await pause();
	expect(t.core.workbook).toBe(t.workbook);
	t.ok()!.click();
	await confirm(t);
	expect(t.value(1)).toBe('second');
	await closing;
	expect(t.core.workbook).toBeUndefined();
});

const OWN = { Module1: 'Public Sub Own()\n Range("D1").Value2 = "own"\nEnd Sub' };

it('starts no macro of the workbook while a linked macro runs', async () => {
	const t = await halfWay({ caller: OWN });
	expect(t.core.ctx.runAssignedMacro!('Own')).toBe(false);
	await t.core.vba.open('macros');
	const list = t.host.shadowRoot!.querySelector<OfficeUiVbaMacrosDialog>(
		'office-ui-vba-macros-dialog',
	)!;
	const start = () =>
		list.dispatchEvent(
			new CustomEvent(VBA_MACROS_EVENTS.run, {
				detail: { macro: { name: 'Own', qualifiedName: 'Module1.Own' } },
			}),
		);
	expect(list.model.canRun).toBe(false);
	start();
	await pause();
	expect(t.value(3)).toBeNull();
	t.ok()!.click();
	await t.idle();
	expect(t.value(3)).toBeNull();
	// The list hears that the other macro has ended.
	await expect.poll(() => list.model.canRun).toBe(true);
	start();
	await expect.poll(() => t.value(3)).toBe('own');
});

it('says that a linked macro cannot start while a macro of the workbook runs', async () => {
	const t = await enabled({ caller: { Module1: TWO_STEPS } });
	expect(t.core.ctx.runAssignedMacro!('Mark')).toBe(true);
	await expect.poll(t.ok, SLOW).toBeTruthy();
	t.run()!();
	expect(t.toasts.at(-1)).toContain('Cannot run the macro Mark.');
	t.ok()!.click();
	await t.idle();
	expect(t.value(1)).toBe('second');
});

it('enables another workbook only after the macro that runs, then opens it', async () => {
	const open = `Private Sub Workbook_Open()
 Range("C1").Value2 = "opened after " & Range("B1").Value2
End Sub`;
	const t = await mount({
		linked: { Module1: TWO_STEPS, ThisWorkbook: open },
		targets: ['Tools.xlsm', 'More.xlsm'],
	});
	await t.openLinked();
	await t.openLinked(2, 'More.xlsm');
	t.enable('Tools.xlsm');
	await t.idle();
	t.core.session!.clearRange(0, { start: { row: 0, col: 2 }, end: { row: 0, col: 2 } }, 'contents');
	t.run()!();
	await expect.poll(t.ok, SLOW).toBeTruthy();
	t.enable('More.xlsm');
	t.enable('More.xlsm');
	await pause();
	expect(t.value(2)).toBeNull();
	expect(t.bar('More.xlsm')).toBeDefined();
	t.ok()!.click();
	await expect.poll(() => t.value(2)).toBe('opened after second');
	expect(t.bar('More.xlsm')).toBeUndefined();
});

it('forgets an answer that waits when the workbook is replaced', async () => {
	const t = await mount({
		linked: { Module1: TWO_STEPS },
		targets: ['Tools.xlsm', 'More.xlsm'],
	});
	await t.openLinked();
	await t.openLinked(2, 'More.xlsm');
	t.enable('Tools.xlsm');
	t.run()!();
	await expect.poll(t.ok, SLOW).toBeTruthy();
	t.enable('More.xlsm');
	t.core.setWorkbook(createWorkbook());
	await pause();
	expect(t.started).toHaveBeenCalledOnce();
	expect(t.bars()).toEqual([]);
});

it('lets a handler that an edit of the user started end before the linked macro writes', async () => {
	const t = await halfWay({
		caller: {
			Sheet1: `Private Sub Worksheet_Change(ByVal Target As Range)
 If Target.Address <> "$E$1" Then Exit Sub
 Range("F1").Value2 = "start " & Range("B1").Value2
 MsgBox "Handler"
 Range("F1").Value2 = Range("F1").Value2 & " end " & Range("B1").Value2
End Sub`,
		},
	});
	t.core.session!.setCellInput(0, 0, 4, 'typed');
	await expect.poll(() => t.value(5)).toBe('start ');
	// The second box waits for the first.
	const first = t.ok();
	first!.click();
	await expect.poll(() => t.ok() !== first && !!t.ok()).toBe(true);
	await pause();
	expect(t.value(1)).toBeNull();
	t.ok()!.click();
	await expect.poll(() => t.value(1)).toBe('second');
	expect(t.value(5)).toBe('start  end ');
});

it('closes the password question when the workbook is replaced', async () => {
	const { encryptOoxmlPackage } = await import('ooxml-core/crypto');
	const t = await mount({ targets: [] });
	t.workbook.externalLinks = [linkTo('Tools.xlsm')];
	t.resolve.mockResolvedValue({ bytes: new Uint8Array(await encryptOoxmlPackage(t.bytes, 'pw')) });
	await t.click();
	t.button('Open').click();
	const asks = () => t.host.shadowRoot!.querySelector('[data-dialog="open-password"]');
	await expect.poll(asks).not.toBeNull();
	t.core.setWorkbook(createWorkbook());
	expect(asks()).toBeNull();
	await pause();
	expect(t.bars()).toEqual([]);
	expect(t.toasts).toEqual([]);
});
