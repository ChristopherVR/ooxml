// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createWorkbook, saveXlsx, workbookVbaProject } from 'ooxml-core/xlsx';
import { loadWorkbook } from 'ooxml-core/xlsx/load';
import type { DocumentSaveMeta, DocumentStorage } from 'ooxml-core/embedding';
import { runFileCommand } from './editor-files';
import { OPEN_ACCEPT, saveExtension } from './file-commands';
import { shellFixture } from './test-support/shell';

afterEach(() => {
	vi.restoreAllMocks();
	document.body.innerHTML = '';
});

describe('OpenDocument spreadsheets in the file commands', () => {
	it('never converts a macro workbook on Save just because it has an .ods name', async () => {
		const project = Uint8Array.of(1, 2, 3);
		const book = await loadWorkbook(await saveXlsx(createWorkbook(), { vbaProject: project }));
		const { core } = shellFixture(book);
		core.fileName = 'Renamed.ods';
		const save = vi.fn(async (_bytes: Uint8Array, _meta: DocumentSaveMeta) => undefined);
		core.storage = { save };
		await runFileCommand(core, 'save', undefined);
		const [bytes, meta] = save.mock.calls[0]!;
		expect(meta.fileName).toBe('Renamed.xlsm');
		expect(workbookVbaProject(await loadWorkbook(bytes))).toEqual(project);
	});

	it('confirms an .ods copy and leaves the edited add-in open and unsaved', async () => {
		const book = createWorkbook();
		book.format = 'xlam';
		const { core, host } = shellFixture(book);
		core.fileName = 'Tools.xlam';
		core.dirty.set(true);
		const save = vi.fn(async (_bytes: Uint8Array, _meta: DocumentSaveMeta) => undefined);
		core.storage = { save };
		for (const button of ['cancel', 'confirm']) {
			const pending = runFileCommand(core, 'saveAs', 'Copy.ods');
			const dialog = host.shadowRoot!.querySelector('office-ui-message-dialog')!;
			expect(dialog.shadowRoot!.textContent).toContain('add-ins or macros');
			dialog.shadowRoot!.querySelector<HTMLButtonElement>(`button.${button}`)!.click();
			await pending;
			if (button === 'cancel') expect(save).not.toHaveBeenCalled();
			expect(core.fileName).toBe('Tools.xlam');
			expect(core.dirty.dirty).toBe(true);
		}
		expect((await loadWorkbook(save.mock.calls[0]![0])).format).toBe('ods');
		await runFileCommand(core, 'save', undefined);
		expect((await loadWorkbook(save.mock.calls[1]![0])).format).toBe('xlam');
	});

	it('offers .ods and .fods in the Open picker and keeps .ods on save', () => {
		expect(OPEN_ACCEPT.split(',')).toEqual(expect.arrayContaining(['.ods', '.fods']));
		expect(saveExtension('Budget.ods', undefined)).toBe('ods');
		expect(saveExtension('Budget.FODS', undefined)).toBe('ods');
		expect(saveExtension('Budget.xls', undefined)).toBe('xlsx');
	});

	it('saves a workbook named .ods as an .ods package with the OpenDocument type', async () => {
		const { core } = shellFixture();
		const saves: Array<[Uint8Array, DocumentSaveMeta]> = [];
		const storage: DocumentStorage = {
			save: async (bytes, meta) => {
				saves.push([bytes, meta]);
				return undefined;
			},
		};
		core.storage = storage;
		core.fileName = 'Budget.ods';
		const chrome = { setSaveState: vi.fn(), fileNameChanged: vi.fn() };
		await runFileCommand(core, 'save', undefined, { chrome });
		const [bytes, meta] = saves[0]!;
		expect(meta.mimeType).toBe('application/vnd.oasis.opendocument.spreadsheet');
		expect(meta.fileName).toBe('Budget.ods');
		const book = await loadWorkbook(bytes);
		expect(book.format).toBe('ods');
	});

	it('Save As with an .ods name writes an .ods and keeps the name', async () => {
		const { core } = shellFixture();
		const saves: Array<[Uint8Array, DocumentSaveMeta]> = [];
		core.storage = {
			save: async (bytes, meta) => {
				saves.push([bytes, meta]);
				return undefined;
			},
		};
		const chrome = { setSaveState: vi.fn(), fileNameChanged: vi.fn() };
		await runFileCommand(core, 'saveAs', 'Copy.ods', { chrome });
		expect(core.fileName).toBe('Copy.ods');
		expect((await loadWorkbook(saves[0]![0])).format).toBe('ods');
	});
});
