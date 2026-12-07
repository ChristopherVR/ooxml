import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { NS } from '../../xml';
import { parseRange } from '../address';
import { createEditSession } from '../edit/session';
import { cellView } from '../layout/cell-view';
import type { Workbook } from '../model';
import { loadXlsx } from '../read';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write';
import { BUILTIN_NUMBER_FORMATS } from './builtins';
import { numberFormatLocale } from './locale';

const DATE_AND_TIME = 36923.33691; // 2001-02-01 08:05:09
const FRENCH = numberFormatLocale('fr-FR')!;
const BUILTINS = [14, 15, 16, 17, 20, 21, 22];
const EXCEL_FR: readonly [string, string][] = [
	['01/02/2001', '2/1/2001'],
	['01-févr-01', '1-févr-01'],
	['01-févr', '1-févr'],
	['févr-01', 'févr-01'],
	['08:05', '8:05'],
	['08:05:09', '8:05:09'],
	['01/02/2001 08:05', '2/1/2001 8:05'],
];

async function example(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(await saveXlsx(createWorkbook()));
	const numFmts = BUILTINS.map(
		(id, i) => `<numFmt numFmtId="${164 + i}" formatCode="${BUILTIN_NUMBER_FORMATS[id]}"/>`,
	);
	const xf = (id: number) => `<xf numFmtId="${id}" applyNumberFormat="1"/>`;
	const xfs = BUILTINS.flatMap((id, i) => [xf(id), xf(164 + i)]);
	const rows = BUILTINS.map(
		(_, i) =>
			`<row r="${i + 1}"><c r="A${i + 1}" s="${2 * i + 1}"><v>${DATE_AND_TIME}</v></c><c r="B${i + 1}" s="${2 * i + 2}"><v>${DATE_AND_TIME}</v></c></row>`,
	);
	zip.file(
		'xl/styles.xml',
		`<styleSheet xmlns="${NS.x}"><numFmts count="${numFmts.length}">${numFmts.join('')}</numFmts><cellXfs count="${xfs.length + 1}">${xf(0)}${xfs.join('')}</cellXfs></styleSheet>`,
	);
	zip.file(
		'xl/worksheets/sheet1.xml',
		`<worksheet xmlns="${NS.x}"><sheetData>${rows.join('')}</sheetData></worksheet>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const displayed = (book: Workbook) =>
	BUILTINS.map((_, row) =>
		[0, 1].map((col) => cellView(book, 0, row, col, undefined, { numberLocale: FRENCH }).text),
	);

describe('built-in and declared number format origin', () => {
	it('matches Excel’s regional output only on the built-in styles', async () => {
		expect(displayed(await loadXlsx(await example()))).toEqual(EXCEL_FR);
	});

	it('keeps both style IDs and their distinct regional behavior after save/reopen', async () => {
		const opened = await loadXlsx(await example());
		// An unrelated edit must not silently turn the authored format into a built-in.
		createEditSession(opened).applyStyle(0, [parseRange('B1')!], { font: { bold: true } });
		const rewritten = await saveXlsx(opened);
		const zip = await JSZip.loadAsync(rewritten);
		const styles = await zip.file('xl/styles.xml')!.async('string');
		for (const [i, id] of BUILTINS.entries()) {
			expect(styles).toContain(
				`<numFmt numFmtId="${164 + i}" formatCode="${BUILTIN_NUMBER_FORMATS[id]}"/>`,
			);
			expect(styles).toContain(`<xf numFmtId="${164 + i}"`);
			expect(styles).toContain(`<xf numFmtId="${id}"`);
		}
		expect(displayed(await loadXlsx(rewritten))).toEqual(EXCEL_FR);
	});

	it('continues to use the built-in format for a matching editor-created style', async () => {
		const workbook = createWorkbook();
		const edit = createEditSession(workbook);
		edit.setCellValue(0, 0, 0, DATE_AND_TIME);
		edit.applyStyle(0, [parseRange('A1')!], { numFmt: 'm/d/yyyy' });
		const bytes = await saveXlsx(workbook);
		const zip = await JSZip.loadAsync(bytes);
		const styles = await zip.file('xl/styles.xml')!.async('string');
		expect(styles).toContain('<xf numFmtId="14"');
		expect(styles).not.toContain('<numFmts');
		const reopened = await loadXlsx(bytes);
		expect(cellView(reopened, 0, 0, 0, undefined, { numberLocale: FRENCH }).text).toBe(
			'01/02/2001',
		);
	});
});
