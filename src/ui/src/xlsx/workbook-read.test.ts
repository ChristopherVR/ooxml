import { afterEach, describe, expect, it, vi } from 'vitest';
import { createWorkbook, saveXlsx } from 'ooxml-core/xlsx';
import { isZipPackage, readWorkbook } from './workbook-read';

const loader = vi.hoisted(() => ({ loadWorkbook: vi.fn() }));
vi.mock('ooxml-core/xlsx/load', () => loader);

afterEach(() => loader.loadWorkbook.mockReset());

describe('readWorkbook', () => {
	it('reads a plain package without the format loader', async () => {
		const bytes = await saveXlsx(createWorkbook());
		expect(isZipPackage(bytes)).toBe(true);
		const workbook = await readWorkbook(bytes, { fileName: 'Book1.xlsx' });
		expect(workbook.sheets.length).toBeGreaterThan(0);
		expect(workbook.format).toBe('xlsx');
		expect(loader.loadWorkbook).not.toHaveBeenCalled();
	});

	it('never marks a workbook macro-enabled by the name it was opened under', async () => {
		const bytes = await saveXlsx(createWorkbook());
		const workbook = await readWorkbook(bytes, { fileName: 'Budget.xlsm' });
		expect(workbook.format).toBe('xlsx');
		expect(loader.loadWorkbook).not.toHaveBeenCalled();
	});

	it('hands other files, a password and unreadable packages to the format loader', async () => {
		const loaded = createWorkbook();
		loader.loadWorkbook.mockResolvedValue(loaded);
		const legacy = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
		expect(await readWorkbook(legacy, { fileName: 'Old.xls' })).toBe(loaded);
		expect(loader.loadWorkbook).toHaveBeenLastCalledWith(legacy, { fileName: 'Old.xls' });

		const plain = await saveXlsx(createWorkbook());
		await readWorkbook(plain, { password: 'secret' });
		expect(loader.loadWorkbook).toHaveBeenLastCalledWith(plain, { password: 'secret' });

		// A zip the main entry cannot read (an .xlsb, a damaged file): the format loader reports it.
		const damaged = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0, 0, 0, 0]);
		await readWorkbook(damaged, { fileName: 'Book.xlsb' });
		expect(loader.loadWorkbook).toHaveBeenLastCalledWith(damaged, { fileName: 'Book.xlsb' });
		expect(loader.loadWorkbook).toHaveBeenCalledTimes(3);
	});
});
