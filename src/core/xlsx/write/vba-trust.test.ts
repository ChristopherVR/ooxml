// Macros a workbook does not declare are never saved as runnable: only the trusted project (one
// related from a workbook that was macro-enabled when loaded) and macro sheets of such a workbook
// keep the macro-enabled type, whatever the file name, `format` or save options say.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { OTHER_PROJECT, SYNTHETIC_PROJECT } from '../../opc/__fixtures__/vba-packages';
import { loadWorkbook } from '../load/detect';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx, xlsxSaveExtension } from './index';
import { relatesType } from '../../test-support/security-corpus/rels';

const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const SHEET_REL = 'http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet';
const INTL_REL = 'http://schemas.microsoft.com/office/2006/relationships/xlIntlMacrosheet';
const XLSM_TYPE = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const MACRO_SHEET = `<?xml version="1.0" encoding="UTF-8"?><xm:macrosheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData><row r="1"><c r="A1" t="str"><f>HALT()</f><v>x</v></c></row></sheetData></xm:macrosheet>`;

interface Smuggled {
	project?: 'internal' | 'external';
	macroSheet?: 'xl' | 'intl';
	macroType?: boolean;
}

/** A workbook with a project and an Auto_Open macro sheet, under the type asked for. */
async function smuggled(options: Smuggled): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(await saveXlsx(createWorkbook({ sheets: ['Sheet1'] })));
	let rels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
	let types = await zip.file('[Content_Types].xml')!.async('string');
	let book = await zip.file('xl/workbook.xml')!.async('string');
	const relate = (xml: string) =>
		(rels = rels.replace('</Relationships>', `${xml}</Relationships>`));
	if (options.project === 'internal') {
		zip.file('xl/vbaProject.bin', SYNTHETIC_PROJECT);
		relate(`<Relationship Id="rId900" Type="${VBA_REL}" Target="vbaProject.bin"/>`);
		types = types.replace(
			'</Types>',
			'<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
		);
	} else if (options.project === 'external')
		relate(
			`<Relationship Id="rId900" Type="${VBA_REL}" Target="https://example.invalid/p.bin" TargetMode="External"/>`,
		);
	if (options.macroSheet) {
		const intl = options.macroSheet === 'intl';
		zip.file('xl/macrosheets/sheet1.xml', MACRO_SHEET);
		relate(
			`<Relationship Id="rId901" Type="${intl ? INTL_REL : SHEET_REL}" Target="macrosheets/sheet1.xml"/>`,
		);
		types = types.replace(
			'</Types>',
			`<Override PartName="/xl/macrosheets/sheet1.xml" ContentType="application/vnd.ms-excel.${intl ? 'intlmacrosheet' : 'macrosheet'}+xml"/></Types>`,
		);
		book = book
			.replace('</sheets>', '<sheet name="Macro1" sheetId="9" r:id="rId901"/></sheets>')
			.replace(
				'</sheets>',
				'</sheets><definedNames><definedName name="_xlnm.Auto_Open">Macro1!$A$1</definedName></definedNames>',
			);
		if (!book.includes('xmlns:r='))
			book = book.replace(
				'<workbook ',
				'<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ',
			);
	}
	if (options.macroType)
		types = types.replace(
			'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
			XLSM_TYPE,
		);
	zip.file('xl/_rels/workbook.xml.rels', rels);
	zip.file('[Content_Types].xml', types);
	zip.file('xl/workbook.xml', book);
	return zip.generateAsync({ type: 'uint8array' });
}

/** What a saved package would let Excel run. */
async function runnable(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	const types = await zip.file('[Content_Types].xml')!.async('string');
	const rels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
	return {
		macroEnabled: types.includes(XLSM_TYPE),
		project: relatesType(rels, VBA_REL),
		macroSheet:
			relatesType(rels, SHEET_REL) || relatesType(rels, INTL_REL) || types.includes('macrosheet'),
	};
}

const NOTHING = { macroEnabled: false, project: false, macroSheet: false };

describe('xlsx save trusts only declared macros', () => {
	for (const macroSheet of ['xl', 'intl'] as const)
		it(`removing an undeclared project never makes a ${macroSheet} macro sheet runnable`, async () => {
			const workbook = await loadXlsx(await smuggled({ project: 'internal', macroSheet }));
			expect(workbook.vba).toMatchObject({ suspicious: true, trusted: false });
			const saved = await saveXlsx(workbook, { vbaProject: null });
			expect(await runnable(saved)).toEqual(NOTHING);
			expect(xlsxSaveExtension(workbook, { vbaProject: null })).toBe('xlsx');
			expect(await runnable(await saveXlsx(workbook))).toEqual(NOTHING);
			expect(xlsxSaveExtension(workbook)).toBe('xlsx');
		});

	it('never upgrades an undeclared package by its file name, nor carries an external project', async () => {
		const bytes = await smuggled({ project: 'external', macroSheet: 'intl' });
		const workbook = await loadWorkbook(bytes, { fileName: 'Book1.xlsm' });
		expect(workbook.format).toBe('xlsx');
		expect(workbook.vba).toMatchObject({ suspicious: true, trusted: false });
		expect(await runnable(await saveXlsx(workbook))).toEqual(NOTHING);
	});

	it('adding a project to a workbook with undeclared macro sheets keeps them as worksheets', async () => {
		const workbook = await loadXlsx(await smuggled({ macroSheet: 'xl' }));
		const saved = await saveXlsx(workbook, { vbaProject: OTHER_PROJECT });
		expect(await runnable(saved)).toEqual({ macroEnabled: true, project: true, macroSheet: false });
		expect((await JSZip.loadAsync(saved)).file('xl/vbaProject.bin')).not.toBeNull();
	});

	it('keeps the macro sheets of a workbook that declared them', async () => {
		const workbook = await loadXlsx(
			await smuggled({ project: 'internal', macroSheet: 'intl', macroType: true }),
		);
		expect(workbook.vba).toMatchObject({ trusted: true, macroSheets: true });
		expect(await runnable(await saveXlsx(workbook))).toEqual({
			macroEnabled: true,
			project: true,
			macroSheet: true,
		});
		expect(await runnable(await saveXlsx(workbook, { vbaProject: null }))).toMatchObject({
			macroEnabled: true,
			project: false,
			macroSheet: true,
		});
	});

	it('keeps a trusted project by its relationship whatever the part is called', async () => {
		const workbook = await loadXlsx(await smuggled({ project: 'internal', macroType: true }));
		expect(workbook.vba?.trusted).toBe(true);
		const saved = await saveXlsx(workbook);
		expect(await runnable(saved)).toMatchObject({ macroEnabled: true, project: true });
		expect(
			new Uint8Array(
				await (await JSZip.loadAsync(saved)).file('xl/vbaProject.bin')!.async('uint8array'),
			),
		).toEqual(SYNTHETIC_PROJECT);
	});
});
