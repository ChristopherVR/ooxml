import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { OTHER_PROJECT, SYNTHETIC_PROJECT } from '../../opc/__fixtures__/vba-packages';
import { getCell } from '../cells';
import { createEditSession } from '../edit/session';
import { loadWorkbook } from '../load/detect';
import { loadXlsx } from '../read/index';
import { saveXlsx, workbookVbaProject, xlsxSaveExtension } from './index';

const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
const XLSM_TYPE = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const XLAM_TYPE = 'application/vnd.ms-excel.addin.macroEnabled.main+xml';
const XLSX_TEMPLATE =
	'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml';
const XLSM_TEMPLATE = 'application/vnd.ms-excel.template.macroEnabled.main+xml';
const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const SIG_REL = 'http://schemas.microsoft.com/office/2014/relationships/vbaProjectSignatureAgile';

const plainBytes = () =>
	new Uint8Array(
		readFileSync(path.join(import.meta.dirname, '..', '__fixtures__', 'excel-1904.xlsx')),
	);

/** The plain fixture with a related project (as Excel writes it) and, optionally, a signature. */
async function withProject(options: { macroType?: boolean; signed?: boolean } = {}) {
	const zip = await JSZip.loadAsync(plainBytes());
	zip.file('xl/vbaProject.bin', SYNTHETIC_PROJECT);
	const rels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
	zip.file(
		'xl/_rels/workbook.xml.rels',
		rels.replace(
			'</Relationships>',
			`<Relationship Id="rId99" Type="${VBA_REL}" Target="vbaProject.bin"/></Relationships>`,
		),
	);
	let types = (await zip.file('[Content_Types].xml')!.async('string')).replace(
		'</Types>',
		'<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
	);
	if (options.macroType !== false) types = types.replace(XLSX_TYPE, XLSM_TYPE);
	if (options.signed) {
		zip.file('xl/vbaProjectSignatureAgile.bin', Uint8Array.of(0x30, 0x82));
		zip.file(
			'xl/_rels/vbaProject.bin.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${SIG_REL}" Target="vbaProjectSignatureAgile.bin"/></Relationships>`,
		);
		types = types.replace(
			'</Types>',
			'<Override PartName="/xl/vbaProjectSignatureAgile.bin" ContentType="application/vnd.ms-office.vbaProjectSignatureAgile"/></Types>',
		);
	}
	zip.file('[Content_Types].xml', types);
	return zip.generateAsync({ type: 'uint8array' });
}

async function unzip(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	return {
		zip,
		text: (name: string) => zip.file(name)!.async('string'),
		bytes: (name: string) => zip.file(name)?.async('uint8array'),
	};
}

describe('xlsx VBA projects', () => {
	it('describes a loaded project and keeps it byte for byte', async () => {
		const workbook = await loadXlsx(await withProject({ signed: true }));
		expect(workbook.vba).toMatchObject({
			hasProject: true,
			partName: 'xl/vbaProject.bin',
			macroEnabled: true,
			signed: true,
			suspicious: false,
		});
		expect(workbookVbaProject(workbook)).toEqual(SYNTHETIC_PROJECT);
		expect(xlsxSaveExtension(workbook)).toBe('xlsm');
		const saved = await unzip(await saveXlsx(workbook));
		expect(await saved.bytes('xl/vbaProject.bin')).toEqual(SYNTHETIC_PROJECT);
		// An unchanged project keeps its signature, which still matches it.
		expect(await saved.bytes('xl/vbaProjectSignatureAgile.bin')).toBeDefined();
		expect(await saved.text('[Content_Types].xml')).toContain(XLSM_TYPE);
	});

	it('adds a project to an .xlsx, saving a macro-enabled workbook', async () => {
		const workbook = await loadXlsx(plainBytes());
		expect(workbook.vba).toBeUndefined();
		const options = { vbaProject: SYNTHETIC_PROJECT };
		expect(xlsxSaveExtension(workbook, options)).toBe('xlsm');
		const bytes = await saveXlsx(workbook, options);
		const saved = await unzip(bytes);
		const types = await saved.text('[Content_Types].xml');
		expect(types).toContain(`<Override PartName="/xl/workbook.xml" ContentType="${XLSM_TYPE}"/>`);
		expect(types).toContain('application/vnd.ms-office.vbaProject');
		expect(await saved.text('xl/_rels/workbook.xml.rels')).toContain(VBA_REL);
		expect(await saved.bytes('xl/vbaProject.bin')).toEqual(SYNTHETIC_PROJECT);
		const reloaded = await loadXlsx(bytes);
		expect(reloaded.format).toBe('xlsm');
		expect(reloaded.vba).toMatchObject({ hasProject: true, macroEnabled: true, suspicious: false });
	});

	it('replaces a project and drops its signature', async () => {
		const workbook = await loadXlsx(await withProject({ signed: true }));
		const notices: string[] = [];
		const saved = await unzip(
			await saveXlsx(workbook, {
				vbaProject: OTHER_PROJECT,
				onVbaNotices: (list) => notices.push(...list.map((notice) => notice.code)),
			}),
		);
		expect(notices).toEqual(['signatures-removed', 'project-replaced']);
		expect(await saved.bytes('xl/vbaProject.bin')).toEqual(OTHER_PROJECT);
		expect(saved.zip.file('xl/vbaProjectSignatureAgile.bin')).toBeNull();
		expect(await saved.text('[Content_Types].xml')).not.toContain('Signature');
	});

	it('removes a project, saving an .xlsx', async () => {
		const workbook = await loadXlsx(await withProject({ signed: true }));
		expect(xlsxSaveExtension(workbook, { vbaProject: null })).toBe('xlsx');
		const bytes = await saveXlsx(workbook, { vbaProject: null });
		const saved = await unzip(bytes);
		expect(saved.zip.file('xl/vbaProject.bin')).toBeNull();
		expect(await saved.text('[Content_Types].xml')).toContain(XLSX_TYPE);
		expect(await saved.text('xl/_rels/workbook.xml.rels')).not.toContain('vbaProject');
		expect((await loadXlsx(bytes)).vba).toBeUndefined();
	});

	it('never makes a project its content type does not declare runnable', async () => {
		const bytes = await withProject({ macroType: false });
		const workbook = await loadWorkbook(bytes, { fileName: 'Book1.xlsm' });
		expect(workbook.vba).toMatchObject({ hasProject: true, suspicious: true });
		expect(workbook.format).toBe('xlsx');
		expect(workbook.warnings.join(' ')).toContain('never run nor saved as runnable');
		expect(xlsxSaveExtension(workbook)).toBe('xlsx');
		const saved = await unzip(await saveXlsx(workbook));
		expect(saved.zip.file('xl/vbaProject.bin')).toBeNull();
		expect(await saved.text('[Content_Types].xml')).not.toContain('macroEnabled');
	});
});

describe('Excel add-in saves', () => {
	async function addInBytes(project: boolean) {
		const zip = await JSZip.loadAsync(project ? await withProject({ signed: true }) : plainBytes());
		const types = await zip.file('[Content_Types].xml')!.async('string');
		zip.file('[Content_Types].xml', types.replace(project ? XLSM_TYPE : XLSX_TYPE, XLAM_TYPE));
		return zip.generateAsync({ type: 'uint8array' });
	}

	it('keeps the add-in type, project, and project signature through a cell edit', async () => {
		const workbook = await loadWorkbook(await addInBytes(true), { fileName: 'renamed.xlsx' });
		expect(workbook.format).toBe('xlam');
		expect(xlsxSaveExtension(workbook)).toBe('xlam');
		createEditSession(workbook).setCellValue(0, 10, 0, 'Updated');
		const bytes = await saveXlsx(workbook);
		const saved = await unzip(bytes);
		expect(await saved.text('[Content_Types].xml')).toContain(XLAM_TYPE);
		expect(await saved.bytes('xl/vbaProject.bin')).toEqual(SYNTHETIC_PROJECT);
		expect(await saved.bytes('xl/vbaProjectSignatureAgile.bin')).toEqual(Uint8Array.of(0x30, 0x82));
		const reopened = await loadWorkbook(bytes);
		expect(reopened.format).toBe('xlam');
		expect(reopened.vba).toMatchObject({ trusted: true, signed: true });
		expect(getCell(reopened.sheets[0]!, 10, 0)?.value).toBe('Updated');
	});

	it('keeps an add-in with no project, including after explicit project removal', async () => {
		const empty = await loadXlsx(await addInBytes(false));
		expect(xlsxSaveExtension(empty)).toBe('xlam');
		expect((await loadXlsx(await saveXlsx(empty))).format).toBe('xlam');
		const workbook = await loadXlsx(await addInBytes(true));
		const removed = await loadXlsx(await saveXlsx(workbook, { vbaProject: null }));
		expect(removed.format).toBe('xlam');
		expect(workbookVbaProject(removed)).toBeUndefined();
	});

	it('converts only on request and ignores a misleading add-in file name', async () => {
		const workbook = await loadXlsx(await addInBytes(true));
		const converted = await loadXlsx(await saveXlsx(workbook, { packageKind: 'workbook' }));
		expect(converted.format).toBe('xlsm');
		expect(workbookVbaProject(converted)).toEqual(SYNTHETIC_PROJECT);
		const plain = await loadWorkbook(plainBytes(), { fileName: 'renamed.xlam' });
		expect(plain.format).toBe('xlsx');
		expect(xlsxSaveExtension(plain)).toBe('xlsx');
	});
});

describe('Excel template saves', () => {
	async function templateBytes() {
		const zip = await JSZip.loadAsync(plainBytes());
		zip.file(
			'[Content_Types].xml',
			(await zip.file('[Content_Types].xml')!.async('string')).replace(XLSX_TYPE, XLSX_TEMPLATE),
		);
		return zip.generateAsync({ type: 'uint8array' });
	}

	it('recognises a template from its content, then loads an edited save as a template again', async () => {
		const workbook = await loadWorkbook(await templateBytes(), { fileName: 'renamed.xlsx' });
		expect(workbook.format).toBe('xltx');
		createEditSession(workbook).setCellValue(0, 10, 0, 'Template placeholder');
		expect(xlsxSaveExtension(workbook)).toBe('xltx');

		const bytes = await saveXlsx(workbook);
		const saved = await unzip(bytes);
		expect(await saved.text('[Content_Types].xml')).toContain(XLSX_TEMPLATE);
		const reloaded = await loadWorkbook(bytes);
		expect(reloaded.format).toBe('xltx');
		expect(getCell(reloaded.sheets[0]!, 10, 0)?.value).toBe('Template placeholder');
	});

	it('keeps template kind when adding, retaining, and removing a project', async () => {
		const workbook = await loadXlsx(await templateBytes());
		const options = { vbaProject: SYNTHETIC_PROJECT };
		expect(xlsxSaveExtension(workbook, options)).toBe('xltm');
		const macro = await loadWorkbook(await saveXlsx(workbook, options));
		expect(macro.format).toBe('xltm');
		expect(xlsxSaveExtension(macro)).toBe('xltm');

		const kept = await unzip(await saveXlsx(macro));
		expect(await kept.text('[Content_Types].xml')).toContain(XLSM_TEMPLATE);
		expect(await kept.bytes('xl/vbaProject.bin')).toEqual(SYNTHETIC_PROJECT);

		const remove = { vbaProject: null };
		expect(xlsxSaveExtension(macro, remove)).toBe('xltx');
		const stripped = await unzip(await saveXlsx(macro, remove));
		expect(await stripped.text('[Content_Types].xml')).toContain(XLSX_TEMPLATE);
		expect(await stripped.bytes('xl/vbaProject.bin')).toBeUndefined();
	});

	it('does not use a template file name as a substitute for a template declaration', async () => {
		const workbook = await loadWorkbook(plainBytes(), { fileName: 'renamed.xltx' });
		expect(workbook.format).toBe('xlsx');
		expect(xlsxSaveExtension(workbook)).toBe('xlsx');
	});
});

it.each([false, true])(
	'converts workbook and template kind without changing VBA trust (%s)',
	async (macroEnabled) => {
		const source = await loadXlsx(macroEnabled ? await withProject() : plainBytes());
		const options = { packageKind: 'template' } as const;
		expect(xlsxSaveExtension(source, options)).toBe(macroEnabled ? 'xltm' : 'xltx');
		const template = await loadXlsx(await saveXlsx(source, options));
		expect(template.format).toBe(macroEnabled ? 'xltm' : 'xltx');
		expect(workbookVbaProject(template)).toEqual(macroEnabled ? SYNTHETIC_PROJECT : undefined);

		const reverse = { packageKind: 'workbook' } as const;
		expect(xlsxSaveExtension(template, reverse)).toBe(macroEnabled ? 'xlsm' : 'xlsx');
		const workbook = await loadXlsx(await saveXlsx(template, reverse));
		expect(workbook.format).toBe(macroEnabled ? 'xlsm' : 'xlsx');
		expect(workbookVbaProject(workbook)).toEqual(macroEnabled ? SYNTHETIC_PROJECT : undefined);
		expect(source.format).toBe(macroEnabled ? 'xlsm' : 'xlsx');
	},
);
