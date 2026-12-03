// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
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
	it('offers .ods and .fods in the Open picker and keeps .ods on save', () => {
		expect(OPEN_ACCEPT.split(',')).toEqual(expect.arrayContaining(['.ods', '.fods']));
		expect(saveExtension('Budget.ods')).toBe('ods');
		expect(saveExtension('Budget.FODS')).toBe('ods');
		expect(saveExtension('Budget.xlsm')).toBe('xlsm');
		expect(saveExtension('Budget.xls')).toBe('xlsx');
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
