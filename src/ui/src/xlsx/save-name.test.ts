// A saved workbook is named by what the save writes, never by the name it was opened under: Excel
// refuses a file whose extension does not match its content type.
import JSZip from 'jszip';
import { createWorkbook, loadXlsx, saveXlsx } from 'ooxml-core/xlsx';
import { describe, expect, it } from 'vitest';
import { blobFor, OPEN_ACCEPT, saveExtension, withExtension } from './file-commands';
import { readWorkbook } from './workbook-read';

const PROJECT = Uint8Array.of(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 1, 2, 3);
const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';

/** A plain .xlsx package that relates a project its content type does not declare. */
async function smuggled(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(await saveXlsx(createWorkbook({ sheets: ['Sheet1'] })));
	zip.file('xl/vbaProject.bin', PROJECT);
	const rels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
	zip.file(
		'xl/_rels/workbook.xml.rels',
		rels.replace(
			'</Relationships>',
			`<Relationship Id="rId900" Type="${VBA_REL}" Target="vbaProject.bin"/></Relationships>`,
		),
	);
	return zip.generateAsync({ type: 'uint8array' });
}

describe('Excel save names', () => {
	it('opens and saves an Excel add-in with its declared type even under a workbook name', async () => {
		expect(OPEN_ACCEPT.split(',')).toContain('.xlam');
		const zip = await JSZip.loadAsync(await saveXlsx(createWorkbook(), { vbaProject: PROJECT }));
		const types = await zip.file('[Content_Types].xml')!.async('string');
		zip.file('[Content_Types].xml', types.replace('ms-excel.sheet.', 'ms-excel.addin.'));
		const book = await readWorkbook(await zip.generateAsync({ type: 'uint8array' }), {
			fileName: 'Tools.xlsm',
		});
		expect(book.format).toBe('xlam');
		const name = withExtension('Tools.xlsm', saveExtension('Tools.xlsm', book));
		expect(name).toBe('Tools.xlam');
		expect(blobFor(await saveXlsx(book), name).type).toBe(
			'application/vnd.ms-excel.addin.macroenabled.12',
		);
		expect(saveExtension(name, book, 'workbook')).toBe('xlsm');
		expect(saveExtension(name, book, 'template')).toBe('xltm');
	});

	it('names a workbook that keeps its macros .xlsm, whatever it was opened as', async () => {
		const plain = await saveXlsx(createWorkbook({ sheets: ['Sheet1'] }));
		const macro = await loadXlsx(await saveXlsx(await loadXlsx(plain), { vbaProject: PROJECT }));
		expect(withExtension('Book1.xlsx', saveExtension('Book1.xlsx', macro))).toBe('Book1.xlsm');
	});

	it('names an undeclared project opened as .xlsm .xlsx, and never marks it macro-enabled', async () => {
		const workbook = await readWorkbook(await smuggled(), { fileName: 'Book1.xlsm' });
		expect(workbook.format).toBe('xlsx');
		expect(workbook.vba?.suspicious).toBe(true);
		expect(withExtension('Book1.xlsm', saveExtension('Book1.xlsm', workbook))).toBe('Book1.xlsx');
	});

	it('names a workbook without macros .xlsx even when it was opened as .xlsm', async () => {
		const workbook = await readWorkbook(await saveXlsx(createWorkbook({ sheets: ['Sheet1'] })), {
			fileName: 'Book1.xlsm',
		});
		expect(workbook.format).toBe('xlsx');
		expect(saveExtension('Book1.xlsm', workbook)).toBe('xlsx');
		expect(saveExtension('Book1.ods', workbook)).toBe('ods');
	});
});

it('saves Excel templates with matching file names, MIME types, and package kinds', async () => {
	const zip = await JSZip.loadAsync(await saveXlsx(createWorkbook({ sheets: ['Sheet1'] })));
	const types = await zip.file('[Content_Types].xml')!.async('string');
	zip.file(
		'[Content_Types].xml',
		types.replace('spreadsheetml.sheet.main+xml', 'spreadsheetml.template.main+xml'),
	);
	const template = await readWorkbook(await zip.generateAsync({ type: 'uint8array' }), {
		fileName: 'Budget.xlsx',
	});
	const plainBytes = await saveXlsx(template);
	const plainName = withExtension('Budget.xlsx', saveExtension('Budget.xlsx', template));
	expect(plainName).toBe('Budget.xltx');
	expect(blobFor(plainBytes, plainName).type).toBe(
		'application/vnd.openxmlformats-officedocument.spreadsheetml.template',
	);
	const macroBytes = await saveXlsx(template, { vbaProject: PROJECT });
	const macro = await readWorkbook(macroBytes, { fileName: 'Budget.xlsx' });
	const macroName = withExtension('Budget.xlsx', saveExtension('Budget.xlsx', macro));
	expect(macroName).toBe('Budget.xltm');
	expect(blobFor(macroBytes, macroName).type).toBe(
		'application/vnd.ms-excel.template.macroenabled.12',
	);
});
