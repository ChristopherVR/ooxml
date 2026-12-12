import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { VBA_CONTENT_TYPES, VBA_RELATIONSHIP_TYPES } from '../opc/vba';
import {
	VbaModelError,
	createVbaProjectModel,
	readVbaProject,
	readVbaProjectBin,
	saveVbaProject,
	type VbaHostProduct,
	type VbaProjectModel,
	type VbaProjectRead,
} from './index';

/** Saved by Office through COM (scripts/vba-model-fixtures.ps1). */
const FIXTURES: Record<VbaHostProduct, { file: string; folder: string; documents: string[] }> = {
	excel: { file: 'vba-excel.xlsm', folder: 'xl', documents: ['ThisWorkbook', 'Sheet1'] },
	word: { file: 'vba-word.docm', folder: 'word', documents: ['ThisDocument'] },
	powerpoint: { file: 'vba-powerpoint.pptm', folder: 'ppt', documents: [] },
	visio: { file: 'vba-visio.vsdm', folder: 'visio', documents: ['ThisDocument'] },
};
const fixture = (host: VbaHostProduct): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`./__fixtures__/${FIXTURES[host].file}`, import.meta.url)));

function ok(read: VbaProjectRead): VbaProjectModel {
	if (read.status !== 'ok') throw new Error(`expected a project, got ${JSON.stringify(read)}`);
	return read.project;
}

describe.each(Object.keys(FIXTURES) as VbaHostProduct[])('the %s fixture', (host) => {
	it('reads the modules, their code and the macros Office saved', async () => {
		const project = ok(await readVbaProject(fixture(host)));
		expect(project.host).toBe(host);
		expect(project.locked).toBe(false);
		expect(project.changed).toBe(false);
		const modules = project.modules();
		const byName = new Map(modules.map((module) => [module.name, module]));
		for (const name of FIXTURES[host].documents) expect(byName.get(name)?.kind).toBe('document');
		expect(byName.get('Module1')?.kind).toBe('standard');
		expect(byName.get('Class1')?.kind).toBe('class');
		const module1 = byName.get('Module1')!;
		expect(module1.attributes[0]).toEqual({ name: 'VB_Name', value: 'Module1' });
		expect(module1.code).toContain('Public Function Probe() As String');
		expect(module1.code.startsWith('Attribute')).toBe(false);
		expect(project.macros().map((macro) => macro.qualifiedName)).toEqual(['Module1.Hello']);
		const probe = project.procedures('module1').find((procedure) => procedure.name === 'Probe');
		expect(probe).toMatchObject({ kind: 'Function', scope: 'Public', isMacro: false });
		expect(module1.code.split('\r\n')[probe!.line - 1]).toContain('Function Probe');
		expect(project.references().some((reference) => reference.name === 'stdole')).toBe(true);
	});

	it('writes an unchanged project back byte for byte and leaves the package alone', async () => {
		const bytes = fixture(host);
		const zip = await JSZip.loadAsync(bytes);
		const bin = await zip.file(`${FIXTURES[host].folder}/vbaProject.bin`)!.async('uint8array');
		const project = ok(await readVbaProject(bytes));
		expect(project.toBytes()).toEqual(bin);
		const saved = await saveVbaProject(bytes, project);
		expect(saved).toEqual({ bytes, changed: false, notices: [] });
	});

	it('round-trips an edited project through the package', async () => {
		const project = ok(await readVbaProject(fixture(host)));
		project.setModuleCode(
			'Module1',
			'Public Function Probe() As Long\n    Probe = 7\nEnd Function',
		);
		project.addModule('standard', { code: 'Public Sub Added()\nEnd Sub' });
		project.renameModule('Class1', 'Counter');
		expect(project.changed).toBe(true);
		const saved = await saveVbaProject(fixture(host), project);
		expect(saved.changed).toBe(true);
		expect(saved.notices.map((notice) => notice.code)).toEqual(['project-replaced']);
		const again = ok(await readVbaProject(saved.bytes));
		const names = again.modules().map((module) => module.name);
		expect(names).toEqual(expect.arrayContaining(['Module1', 'Module2', 'Counter']));
		expect(names).not.toContain('Class1');
		expect(again.module('Module1')!.code).toBe(
			'Public Function Probe() As Long\r\n    Probe = 7\r\nEnd Function\r\n',
		);
		expect(again.module('Counter')!.attributes[0]).toEqual({ name: 'VB_Name', value: 'Counter' });
		expect(again.macros().map((macro) => macro.qualifiedName)).toEqual(['Module2.Added']);
	});
});

describe('the PowerPoint fixture', () => {
	it('requires the same main part as the presentation loader', async () => {
		const bytes = fixture('powerpoint');
		expect(await readVbaProject(bytes, { mainPart: 'ppt/presentation.xml' })).toMatchObject({
			status: 'ok',
		});
		// Another part's project is reported as untrusted, never read, rather than ignored.
		expect(await readVbaProject(bytes, { mainPart: 'ppt/slides/slide1.xml' })).toEqual({
			status: 'untrusted',
			suspicion: ['main-part-mismatch', 'not-macro-enabled', 'unreferenced-project'],
			message: 'The package does not declare a trusted VBA project.',
		});
	});
});

describe('the Word fixture', () => {
	it('keeps vbaData.xml with an edited project unless told otherwise', async () => {
		const bytes = fixture('word');
		const data = await (await JSZip.loadAsync(bytes)).file('word/vbaData.xml')!.async('string');
		const project = ok(await readVbaProject(bytes));
		project.setModuleCode('Module1', "' changed");
		const kept = await saveVbaProject(bytes, project);
		expect(
			await (await JSZip.loadAsync(kept.bytes)).file('word/vbaData.xml')!.async('string'),
		).toBe(data);
		const reset = await saveVbaProject(bytes, project, { keepWordVbaData: false });
		expect(reset.notices.map((notice) => notice.code)).toContain('word-vba-data-reset');
	});
});

describe('edits', () => {
	const excel = async () => ok(await readVbaProject(fixture('excel')));

	it('applies VBA naming rules', async () => {
		const project = await excel();
		expect(project.checkModuleName('module1')).toBe('duplicate');
		expect(project.checkModuleName('VBAProject')).toBe('conflicts-with-project');
		expect(project.checkModuleName('Excel')).toBe('conflicts-with-reference');
		expect(project.checkModuleName('vba')).toBe('conflicts-with-reference');
		expect(project.checkModuleName('Office')).toBe('conflicts-with-reference');
		expect(project.checkModuleName('Sub')).toBe('reserved');
		expect(project.checkModuleName('1abc')).toBe('invalid-characters');
		expect(project.checkModuleName('a'.repeat(32))).toBe('too-long');
		expect(project.checkModuleName('Module1', 'Module1')).toBeUndefined();
		expect(() => project.addModule('standard', { name: 'Sheet1' })).toThrow(VbaModelError);
		expect(project.addModule('class').name).toBe('Class2');
	});

	it('refuses what the VBA editor refuses', async () => {
		const project = await excel();
		const code = (action: () => unknown) => {
			try {
				action();
			} catch (error) {
				return (error as VbaModelError).code;
			}
			return 'none';
		};
		expect(code(() => project.removeModule('ThisWorkbook'))).toBe('unsupported-module');
		expect(code(() => project.renameModule('Sheet1', 'Data'))).toBe('unsupported-module');
		expect(code(() => project.addModule('form' as 'class'))).toBe('unsupported-module');
		expect(code(() => project.setModuleCode('Nope', ''))).toBe('unknown-module');
		expect(code(() => project.setModuleCode('Module1', 'Attribute VB_Name = "X"'))).toBe(
			'invalid-code',
		);
		expect(code(() => project.setModuleCode('Module1', "' 中"))).toBe('unencodable-text');
		expect(project.changed).toBe(false);
	});

	it('bounds the code an edit may add', async () => {
		const read = await readVbaProject(fixture('excel'), {
			limits: { maxModuleChars: 4096, maxModules: 5 },
		});
		const project = ok(read);
		expect(() => project.setModuleCode('Module1', 'x'.repeat(5000))).toThrow(/at most 4096/);
		project.addModule('standard');
		expect(() => project.addModule('standard')).toThrow(/at most 5 modules/);
	});

	it('removes modules and lists macros after the edit', async () => {
		const project = await excel();
		project.removeModule('Class1');
		expect(project.module('Class1')).toBeUndefined();
		project.setModuleCode('ThisWorkbook', 'Sub Workbook_Open()\nEnd Sub\nSub Tidy()\nEnd Sub');
		expect(project.macros().map((macro) => macro.name)).toEqual([
			'ThisWorkbook.Workbook_Open',
			'ThisWorkbook.Tidy',
			'Hello',
		]);
		expect(project.autoExecProcedures()).toEqual([
			expect.objectContaining({
				module: 'ThisWorkbook',
				procedure: expect.objectContaining({ name: 'Workbook_Open' }),
			}),
		]);
	});
});

describe('reading', () => {
	it('reports a package without a project', async () => {
		const zip = await JSZip.loadAsync(fixture('excel'));
		zip.remove('xl/vbaProject.bin');
		const rels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
		zip.file(
			'xl/_rels/workbook.xml.rels',
			rels.replace(/<Relationship [^>]*vbaProject"[^>]*\/>/, ''),
		);
		expect(await readVbaProject(await zip.generateAsync({ type: 'uint8array' }))).toEqual({
			status: 'none',
		});
	});

	it('never reads a project the file type does not declare', async () => {
		const zip = await JSZip.loadAsync(fixture('excel'));
		const types = await zip.file('[Content_Types].xml')!.async('string');
		zip.file(
			'[Content_Types].xml',
			types.replace(
				'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
				'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
			),
		);
		const read = await readVbaProject(await zip.generateAsync({ type: 'uint8array' }));
		expect(read).toMatchObject({ status: 'untrusted', suspicion: ['not-macro-enabled'] });
	});

	it('reports a malformed project instead of throwing', () => {
		expect(readVbaProjectBin(Uint8Array.of(1, 2, 3), { host: 'excel' })).toMatchObject({
			status: 'unreadable',
			reason: 'malformed',
		});
	});

	it('reports signatures and saves a changed project without them', async () => {
		const zip = await JSZip.loadAsync(fixture('excel'));
		zip.file('xl/vbaProjectSignature.bin', Uint8Array.of(1, 2, 3));
		zip.file(
			'xl/_rels/vbaProject.bin.rels',
			`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${VBA_RELATIONSHIP_TYPES.vbaProjectSignature}" Target="vbaProjectSignature.bin"/></Relationships>`,
		);
		const types = await zip.file('[Content_Types].xml')!.async('string');
		zip.file(
			'[Content_Types].xml',
			types.replace(
				'</Types>',
				`<Override PartName="/xl/vbaProjectSignature.bin" ContentType="${VBA_CONTENT_TYPES.vbaProjectSignature}"/></Types>`,
			),
		);
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		const project = ok(await readVbaProject(bytes));
		expect(project.signature).toEqual({ signed: true, parts: ['xl/vbaProjectSignature.bin'] });
		expect(project.signaturesWillBeRemoved).toBe(false);
		project.setModuleCode('Module1', "' changed");
		expect(project.signaturesWillBeRemoved).toBe(true);
		const saved = await saveVbaProject(bytes, project);
		expect(saved.notices.map((notice) => notice.code)).toContain('signatures-removed');
		expect((await JSZip.loadAsync(saved.bytes)).file('xl/vbaProjectSignature.bin')).toBeNull();
	});
});

describe('createVbaProjectModel', () => {
	it('adds a new project to a document and makes it macro-enabled', async () => {
		const zip = await JSZip.loadAsync(fixture('excel'));
		const plain = await (
			await import('../opc/vba')
		).setVbaProjectInPackage(await zip.generateAsync({ type: 'uint8array' }), null);
		const project = createVbaProjectModel('excel', { documentModules: ['ThisWorkbook', 'Sheet1'] });
		expect(project.changed).toBe(true);
		project.addModule('standard', { code: 'Sub Go()\nEnd Sub' });
		const saved = await saveVbaProject(plain.bytes, project);
		expect(saved.extension).toBe('xlsm');
		expect(saved.notices.map((notice) => notice.code)).toEqual([
			'project-added',
			'made-macro-enabled',
		]);
		const again = ok(await readVbaProject(saved.bytes));
		expect(again.modules().map((module) => module.name)).toEqual([
			'ThisWorkbook',
			'Sheet1',
			'Module1',
		]);
	});
});
