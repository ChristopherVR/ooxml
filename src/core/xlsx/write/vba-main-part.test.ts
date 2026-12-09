// A workbook's macros are trusted only from the workbook part the loader read, and only when that
// part is the package's main part: a root relationship to an absent, external or second part never
// lends its content type to the workbook the save writes.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { SYNTHETIC_PROJECT } from '../../opc/__fixtures__/vba-packages';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx, xlsxSaveExtension } from './index';
import { relatesType } from '../../test-support/security-corpus/rels';

const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const XLSM = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
const OFFICE_DOCUMENT =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';

async function edited(bytes: Uint8Array, edit: (zip: JSZip) => unknown) {
	const zip = await JSZip.loadAsync(bytes);
	await edit(zip);
	return zip.generateAsync({ type: 'uint8array' });
}

const replaceIn = async (zip: JSZip, item: string, from: string | RegExp, to: string) =>
	zip.file(item, (await zip.file(item)!.async('string')).replace(from, to));

/** A plain workbook relating a project, whose root points its main part at `roots` instead. */
const ghostWorkbook = async (roots: string[]) =>
	edited(await saveXlsx(createWorkbook({ sheets: ['Sheet1'] })), async (zip) => {
		zip.file('xl/vbaProject.bin', SYNTHETIC_PROJECT);
		const rel = `<Relationship Id="rId900" Type="${VBA_REL}" Target="vbaProject.bin"/>`;
		await replaceIn(
			zip,
			'xl/_rels/workbook.xml.rels',
			'</Relationships>',
			`${rel}</Relationships>`,
		);
		zip.file(
			'xl/_rels/ghost.xml.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel}</Relationships>`,
		);
		await replaceIn(
			zip,
			'[Content_Types].xml',
			'</Types>',
			`<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Override PartName="/xl/ghost.xml" ContentType="${XLSM}"/></Types>`,
		);
		const main = roots
			.map((target, i) => `<Relationship Id="rId9${i}" Type="${OFFICE_DOCUMENT}" ${target}/>`)
			.join('');
		await replaceIn(
			zip,
			'_rels/.rels',
			/<Relationship [^>]*officeDocument\/2006\/relationships\/officeDocument"[^>]*\/>/,
			main,
		);
	});

async function saved(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	return {
		type: (await zip.file('[Content_Types].xml')!.async('string')).match(
			/PartName="\/xl\/workbook.xml" ContentType="([^"]+)"/,
		)?.[1],
		project: relatesType(await zip.file('xl/_rels/workbook.xml.rels')!.async('string'), VBA_REL),
	};
}

describe('xlsx trusts the workbook part it loaded', () => {
	const roots: [string, string[]][] = [
		['an absent main part', ['Target="xl/ghost.xml"']],
		['two main part relationships', ['Target="xl/ghost.xml"', 'Target="xl/workbook.xml"']],
		[
			'an external main part, then an absent one',
			['Target="https://example.invalid/w.xml" TargetMode="External"', 'Target="xl/ghost.xml"'],
		],
	];
	for (const [name, targets] of roots)
		it(`never keeps a project as runnable under ${name}`, async () => {
			const workbook = await loadXlsx(await ghostWorkbook(targets));
			expect(workbook.vba).toMatchObject({ hasProject: true, trusted: false, macroEnabled: false });
			expect(workbook.vba?.suspicion).toContain('main-part-mismatch');
			expect(xlsxSaveExtension(workbook)).toBe('xlsx');
			expect(await saved(await saveXlsx(workbook))).toEqual({ type: XLSX, project: false });
		});

	it('reads a lower-cased macro-enabled type as Excel does', async () => {
		const xlsm = await saveXlsx(createWorkbook({ sheets: ['Sheet1'] }), {
			vbaProject: SYNTHETIC_PROJECT,
		});
		const lower = await edited(xlsm, (zip) =>
			replaceIn(zip, '[Content_Types].xml', XLSM, XLSM.toLowerCase()),
		);
		const workbook = await loadXlsx(lower);
		expect(workbook.format).toBe('xlsm');
		expect(workbook.vba?.trusted).toBe(true);
		expect(await saved(await saveXlsx(workbook))).toEqual({ type: XLSM, project: true });
	});

	it('never trusts a type with parameters or padding, which Excel refuses', async () => {
		const xlsm = await saveXlsx(createWorkbook({ sheets: ['Sheet1'] }), {
			vbaProject: SYNTHETIC_PROJECT,
		});
		for (const type of [`${XLSM}; v=1`, ` ${XLSM} `]) {
			const workbook = await loadXlsx(
				await edited(xlsm, (zip) =>
					replaceIn(zip, '[Content_Types].xml', `"${XLSM}"`, `"${type}"`),
				),
			);
			expect(workbook.vba).toMatchObject({ trusted: false, macroEnabled: false });
			expect(await saved(await saveXlsx(workbook))).toEqual({ type: XLSX, project: false });
		}
	});

	it('saves the workbook it loaded as the one main part, with no project anywhere', async () => {
		const plain = await saveXlsx(createWorkbook({ sheets: ['Sheet1'] }));
		const twoMains = await edited(plain, async (zip) => {
			zip.file('xl/book2.xml', await zip.file('xl/workbook.xml')!.async('uint8array'));
			zip.file('xl/proj2.bin', SYNTHETIC_PROJECT);
			zip.file(
				'xl/_rels/book2.xml.rels',
				`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${VBA_REL}" Target="proj2.bin"/></Relationships>`,
			);
			await replaceIn(
				zip,
				'[Content_Types].xml',
				'</Types>',
				`<Override PartName="/xl/book2.xml" ContentType="${XLSM}"/><Override PartName="/xl/proj2.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>`,
			);
			await replaceIn(
				zip,
				'_rels/.rels',
				'</Relationships>',
				`<Relationship Id="rId92" Type="${OFFICE_DOCUMENT}" Target="xl/book2.xml"/></Relationships>`,
			);
		});
		const workbook = await loadXlsx(twoMains);
		expect(workbook.vba?.suspicion).toContain('main-part-mismatch');
		const out = await saveXlsx(workbook);
		const zip = await JSZip.loadAsync(out);
		const root = await zip.file('_rels/.rels')!.async('string');
		expect(root.match(/relationships\/officeDocument"/g)).toHaveLength(1);
		expect(root).toContain('Target="xl/workbook.xml"');
		expect(zip.file('xl/proj2.bin')).toBeNull();
		expect(await saved(out)).toEqual({ type: XLSX, project: false });
	});
});
