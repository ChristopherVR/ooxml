// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createWorkbook } from 'ooxml-core/xlsx';
import { loadWorkbook, saveWorkbook } from 'ooxml-core/xlsx/load';
import type { DocumentSaveMeta, DocumentStorage, FileCommandDetail } from 'ooxml-core/embedding';
import { loadInto, runFileCommand, startNew } from './editor-files';
import * as fileCommands from './file-commands';
import { shellFixture } from './test-support/shell';
import { XlsxEditorElement, defineXlsxEditor } from './index';

afterEach(() => {
	vi.restoreAllMocks();
	document.body.innerHTML = '';
});

function recording(result?: { fileName: string }) {
	const saves: Array<[Uint8Array, DocumentSaveMeta]> = [];
	const storage: DocumentStorage = {
		save: async (bytes, meta) => {
			saves.push([bytes, meta]);
			return result;
		},
	};
	return { storage, saves };
}
const chrome = () => ({ setSaveState: vi.fn(), fileNameChanged: vi.fn() });

describe('<xlsx-editor> host-owned storage', () => {
	it('is a property of the element', () => {
		defineXlsxEditor();
		const editor = document.createElement('xlsx-editor') as XlsxEditorElement;
		const { storage } = recording();
		editor.storage = storage;
		expect(editor.storage).toBe(storage);
		editor.storage = null;
		expect(editor.storage).toBeUndefined();
	});

	it('hands Save to storage.save instead of downloading, and marks the workbook clean', async () => {
		const { core } = shellFixture();
		const { storage, saves } = recording();
		core.storage = storage;
		core.dirty.set(true);
		const download = vi.spyOn(fileCommands, 'downloadBytes');
		const ui = chrome();
		await runFileCommand(core, 'save', undefined, { chrome: ui });
		expect(download).not.toHaveBeenCalled();
		expect(saves).toHaveLength(1);
		const [bytes, meta] = saves[0]!;
		await expect(loadWorkbook(bytes)).resolves.toHaveProperty('sheets');
		expect(meta).toEqual({
			fileName: 'Book1.xlsx',
			mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
			reason: 'save',
			merge: expect.any(Function),
			onProgress: expect.any(Function),
		});
		expect(core.dirty.dirty).toBe(false);
		expect(ui.setSaveState.mock.calls.map(([state]) => state)).toEqual(['saving', 'saved']);
	});

	it('reports the storage progress to the title bar and then the saved state', async () => {
		const { core } = shellFixture();
		core.storage = {
			save: async (_bytes, meta) => {
				meta.onProgress?.({ phase: 'uploading', loaded: 45, total: 100 });
				meta.onProgress?.({ phase: 'downloading', loaded: 3, total: 10 });
				meta.onProgress?.({ phase: 'merging' });
				return undefined;
			},
		};
		const ui = chrome();
		await runFileCommand(core, 'save', undefined, { chrome: ui });
		expect(ui.setSaveState.mock.calls).toEqual([
			['saving'],
			['saving', 'Saving… 45%'],
			['saving', 'Getting the latest version… 30%'],
			['saving', 'Combining edits…'],
			['saved'],
		]);
	});

	it('reports Save As and takes the name the host reports back', async () => {
		const { core } = shellFixture();
		const { storage, saves } = recording({ fileName: 'Budget final.xlsx' });
		core.storage = storage;
		await runFileCommand(core, 'saveAs', 'Budget', { chrome: chrome() });
		expect(saves[0]![1]).toMatchObject({ fileName: 'Budget.xlsx', reason: 'saveAs' });
		expect(core.fileName).toBe('Budget final.xlsx');
	});

	it.each([undefined, 'invoice' as const])(
		'stores a workbook from File > New (%s) as a new file, then saves to that one',
		async (template) => {
			const { core } = shellFixture();
			const { storage, saves } = recording({ fileName: 'Stored.xlsx' });
			core.storage = storage;
			await runFileCommand(core, 'save', undefined);
			await startNew(core, chrome(), template);
			core.fileName = 'Renamed late.xlsx';
			await runFileCommand(core, 'save', undefined);
			expect(saves[1]![1]).toMatchObject({ fileName: 'Renamed late.xlsx', reason: 'saveAs' });
			expect(saves[1]![1].keepOriginal).toBeUndefined();
			await runFileCommand(core, 'save', undefined);
			expect(saves[2]![1]).toMatchObject({ fileName: 'Stored.xlsx', reason: 'save' });
		},
	);

	it('is a new workbook from the first event the host hears', async () => {
		const { core, host } = shellFixture();
		const heard: boolean[] = [];
		host.addEventListener('workbook-change', () => heard.push(core.startedNew));
		await startNew(core, chrome(), 'invoice');
		expect(heard).toEqual([true]);
	});

	it('ends that when a file opens, not when the host echoes the workbook back', async () => {
		const { core } = shellFixture();
		const { storage, saves } = recording();
		core.storage = storage;
		await runFileCommand(core, 'new', undefined);
		core.setWorkbook(core.workbook);
		expect(core.startedNew).toBe(true);
		await loadInto(core, await saveWorkbook(createWorkbook(), 'xlsx'), 'Opened.xlsx');
		await runFileCommand(core, 'save', undefined);
		expect(saves[0]![1]).toMatchObject({ fileName: 'Opened.xlsx', reason: 'save' });
	});

	it('leaves the shared room before it starts a new workbook', async () => {
		const { core } = shellFixture();
		const old = core.workbook;
		const stop = vi.spyOn(core.collab, 'stop').mockImplementation(() => {
			expect(core.workbook).toBe(old);
		});
		await runFileCommand(core, 'new', undefined);
		expect(stop).toHaveBeenCalledTimes(1);
		expect(core.workbook).not.toBe(old);
	});

	it('hands a template to a host that takes over New', async () => {
		const { core, host } = shellFixture();
		const old = core.workbook;
		const details: FileCommandDetail[] = [];
		host.addEventListener('file-command', (event) => {
			event.preventDefault();
			details.push((event as CustomEvent<FileCommandDetail>).detail);
		});
		await startNew(core, chrome(), 'invoice');
		expect(core.workbook).toBe(old);
		expect(details[0]?.command).toBe('new');
		const { fileName, bytes } = await details[0]!.document!();
		expect(fileName).toBe('Invoice.xlsx');
		await expect(loadWorkbook(bytes)).resolves.toHaveProperty('sheets');
	});

	it('does not call storage when the host cancels file-command', async () => {
		const { core, host } = shellFixture();
		const { storage, saves } = recording();
		core.storage = storage;
		host.addEventListener('file-command', (event) => event.preventDefault());
		await runFileCommand(core, 'save', undefined);
		expect(saves).toHaveLength(0);
	});

	it('reports a failed storage save and stays dirty', async () => {
		const { core, events } = shellFixture();
		core.storage = { save: () => Promise.reject(new Error('offline')) };
		core.dirty.set(true);
		await runFileCommand(core, 'save', undefined, { chrome: chrome() });
		expect(events.filter((event) => event.type === 'workbook-error')).toHaveLength(1);
		expect(core.dirty.dirty).toBe(true);
	});

	it('ignores a second Save while one is pending and stays dirty after a concurrent edit', async () => {
		const { core } = shellFixture();
		let resolve!: () => void;
		const save = vi.fn(() => new Promise<void>((done) => (resolve = done)));
		core.storage = { save };
		core.dirty.set(true);
		const ui = chrome();
		const first = runFileCommand(core, 'save', undefined, { chrome: ui });
		await vi.waitFor(() => expect(save).toHaveBeenCalledTimes(1));
		await runFileCommand(core, 'save', undefined, { chrome: ui });
		expect(save).toHaveBeenCalledTimes(1);
		core.ctx.session()!.setCellInput(0, 0, 0, '5');
		resolve();
		await first;
		expect(core.dirty.dirty).toBe(true);
		expect(ui.setSaveState.mock.calls.at(-1)?.[0]).toBe('dirty');
		const again = runFileCommand(core, 'save', undefined, { chrome: ui });
		await vi.waitFor(() => expect(save).toHaveBeenCalledTimes(2));
		resolve();
		await again;
		expect(core.dirty.dirty).toBe(false);
	});

	it('opens through storage.open instead of the file picker', async () => {
		const { core } = shellFixture();
		const bytes = await saveWorkbook(createWorkbook({ sheets: ['Data'] }), 'xlsx');
		const pick = vi.spyOn(fileCommands, 'pickFile');
		core.storage = {
			save: async () => undefined,
			open: async () => ({ bytes, fileName: 'Data.xlsx' }),
		};
		await runFileCommand(core, 'open', undefined);
		expect(pick).not.toHaveBeenCalled();
		expect(core.fileName).toBe('Data.xlsx');
		expect(core.workbook?.sheets[0]?.name).toBe('Data');
	});

	it('does nothing when storage.open is canceled', async () => {
		const { core } = shellFixture();
		const before = core.workbook;
		core.storage = { save: async () => undefined, open: async () => undefined };
		await runFileCommand(core, 'open', undefined);
		expect(core.workbook).toBe(before);
	});
});

it('Save As converts an ordinary workbook into a template and back', async () => {
	const { core } = shellFixture();
	const { storage, saves } = recording();
	core.storage = storage;
	core.ctx.session()!.setCellInput(0, 0, 0, 'Template content');
	await runFileCommand(core, 'saveAs', 'Budget.xltx');
	const [templateBytes, templateMeta] = saves[0]!;
	expect(templateMeta).toMatchObject({
		fileName: 'Budget.xltx',
		mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.template',
		reason: 'saveAs',
	});
	const template = await loadWorkbook(templateBytes);
	expect(template.format).toBe('xltx');
	expect(template.sheets[0]?.rows.get(0)?.get(0)?.value).toBe('Template content');
	expect(core.fileName).toBe('Budget.xltx');
	expect(core.workbook?.format).toBe('xltx');

	await runFileCommand(core, 'save', undefined);
	expect((await loadWorkbook(saves[1]![0])).format).toBe('xltx');

	await runFileCommand(core, 'saveAs', 'Working copy.xlsx');
	expect((await loadWorkbook(saves[2]![0])).format).toBe('xlsx');
	expect(saves[2]![1].fileName).toBe('Working copy.xlsx');
	expect(core.workbook?.format).toBe('xlsx');
});

it('does not change the open workbook kind or name when template conversion fails', async () => {
	const { core } = shellFixture();
	const original = core.workbook?.format;
	core.storage = {
		save: async () => {
			throw new Error('offline');
		},
	};
	core.dirty.set(true);
	await runFileCommand(core, 'saveAs', 'Budget.xltx');
	expect(core.fileName).toBe('Book1.xlsx');
	expect(core.workbook?.format).toBe(original);
	expect(core.dirty.dirty).toBe(true);
});

it('downloads an exported template with its actual saved extension', async () => {
	const { core } = shellFixture();
	const { storage } = recording();
	core.storage = storage;
	await runFileCommand(core, 'saveAs', 'Budget.xltx');
	const download = vi.spyOn(fileCommands, 'downloadBytes').mockImplementation(() => {});
	await runFileCommand(core, 'export', 'Budget copy.xlsx');
	expect(download).toHaveBeenCalledTimes(1);
	const [, bytes, name] = download.mock.calls[0]!;
	expect(name).toBe('Budget copy.xltx');
	expect((await loadWorkbook(bytes)).format).toBe('xltx');
});
