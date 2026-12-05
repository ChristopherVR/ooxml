import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { getValue } from '../cells';
import { createWorkbook } from '../workbook';
import { putCell } from '../cells';
import { detectWorkbookFormat, loadWorkbook, saveWorkbook } from './detect';

const odsFixture = async (): Promise<Uint8Array> =>
	new Uint8Array(
		await readFile(new URL('../__fixtures__/ods/excel-features.ods', import.meta.url)),
	);

describe('OpenDocument Spreadsheet through loadWorkbook and saveWorkbook', () => {
	it('detects an .ods package by its parts, not its name', async () => {
		expect(detectWorkbookFormat(await odsFixture())).toBe('ods');
		expect(detectWorkbookFormat(await odsFixture(), 'book.xlsx')).toBe('ods');
	});

	it('detects a flat .fods by its root element', () => {
		const flat = `<?xml version="1.0"?><office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:mimetype="application/vnd.oasis.opendocument.spreadsheet"/>`;
		expect(detectWorkbookFormat(new TextEncoder().encode(flat))).toBe('fods');
		expect(detectWorkbookFormat(new TextEncoder().encode('a,b\n<office:document mimetype=x'))).toBe(
			'csv',
		);
	});

	it('loads an .ods and saves it back as an .ods', async () => {
		const book = await loadWorkbook(await odsFixture(), { fileName: 'features.ods' });
		expect(book.format).toBe('ods');
		expect(getValue(book.sheets[0]!, 0, 0)).toBe('Item');
		const saved = await saveWorkbook(book, 'ods');
		expect(detectWorkbookFormat(saved)).toBe('ods');
		const again = await loadWorkbook(saved);
		expect(getValue(again.sheets[0]!, 2, 0)).toBe('Pear\nHalf');
		expect(again.sheets[0]!.rows.get(1)?.get(3)?.formula).toBe('B2*C2');
	});

	it('saves an .xlsx workbook as .ods and an .ods as .xlsx', async () => {
		const book = createWorkbook();
		putCell(book.sheets[0]!, 0, 0, { value: 'x' });
		const ods = await saveWorkbook(book, 'ods');
		const loaded = await loadWorkbook(ods);
		const xlsx = await saveWorkbook(loaded, 'xlsx');
		expect(detectWorkbookFormat(xlsx)).toBe('xlsx');
		expect(getValue((await loadWorkbook(xlsx)).sheets[0]!, 0, 0)).toBe('x');
	});

	it('does not password protect an .ods', async () => {
		await expect(saveWorkbook(createWorkbook(), 'ods', { password: 'x' })).rejects.toThrow(
			/password/,
		);
	});

	it('tells an .xlsb from an .ods', async () => {
		const JSZip = (await import('jszip')).default;
		const zip = new JSZip();
		zip.file('xl/workbook.bin', 'x');
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		expect(detectWorkbookFormat(bytes)).toBe('xlsb');
	});
});
