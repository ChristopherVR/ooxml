import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
	OTHER_PROJECT,
	SYNTHETIC_PROJECT,
	vbaPackageParts,
	type VbaFixture,
} from './__fixtures__/vba-packages';
import { parseContentTypes, contentTypeForPart } from './content-types';
import { parseRelationships } from './relationships';
import { VBA_CONTENT_TYPES, VBA_RELATIONSHIP_TYPES } from './vba-content-types';
import { planVbaProjectEdit } from './vba-edit';
import { applyVbaEditToParts, setVbaProjectInPackage } from './vba-edit-apply';
import { VbaPackageError, type VbaEditOptions } from './vba-edit-plan';
import { inspectVbaPackage, mapPackageReader } from './vba-part';

const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
const XLSM = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const DOCM = 'application/vnd.ms-word.document.macroEnabled.main+xml';
const POTX = 'application/vnd.openxmlformats-officedocument.presentationml.template.main+xml';
const POTM = 'application/vnd.ms-powerpoint.template.macroEnabled.main+xml';
const XLAM = 'application/vnd.ms-excel.addin.macroEnabled.main+xml';
const VSDX = 'application/vnd.ms-visio.drawing.main+xml';
const VSDM = 'application/vnd.ms-visio.drawing.macroEnabled.main+xml';

const decode = (data: Uint8Array | undefined) =>
	data ? new TextDecoder().decode(data) : undefined;

/** Applies the edit and returns the parts, decoded where text, plus the plan. */
async function edited(
	fixture: VbaFixture,
	project: Uint8Array | null,
	options: VbaEditOptions = {},
) {
	const source = vbaPackageParts(fixture);
	const plan = await planVbaProjectEdit(mapPackageReader(source), project, options);
	const encoder = new TextEncoder();
	const parts = new Map(
		[...source].map(([name, data]) => [
			name,
			typeof data === 'string' ? encoder.encode(data) : data,
		]),
	);
	applyVbaEditToParts(parts, plan);
	const types = parseContentTypes(decode(parts.get('[Content_Types].xml')));
	const rels = (item: string) => [...parseRelationships(decode(parts.get(item))).values()];
	return { plan, parts, types, rels, info: await inspectVbaPackage(mapPackageReader(parts)) };
}

describe('adding a project', () => {
	it('turns an .xlsx into an .xlsm', async () => {
		const { plan, parts, types, rels, info } = await edited(
			{ mainPart: 'xl/workbook.xml', mainType: XLSX, printerSettings: true },
			SYNTHETIC_PROJECT,
		);
		expect(plan.extension).toBe('xlsm');
		expect(plan.notices.map((notice) => notice.code)).toEqual([
			'project-added',
			'made-macro-enabled',
		]);
		expect(contentTypeForPart(types, 'xl/workbook.xml')).toBe(XLSM);
		expect(contentTypeForPart(types, 'xl/vbaProject.bin')).toBe(VBA_CONTENT_TYPES.vbaProject);
		expect(parts.get('xl/vbaProject.bin')).toEqual(SYNTHETIC_PROJECT);
		const project = rels('xl/_rels/workbook.xml.rels').filter(
			(rel) => rel.type === VBA_RELATIONSHIP_TYPES.vbaProject,
		);
		expect(project).toHaveLength(1);
		expect(project[0]!.target).toBe('vbaProject.bin');
		expect(rels('xl/_rels/workbook.xml.rels').map((rel) => rel.id)).toEqual(['rId1', 'rId2']);
		// The printer settings keep their own type.
		expect(contentTypeForPart(types, 'xl/printerSettings/printerSettings1.bin')).toContain(
			'printerSettings',
		);
		expect(info).toMatchObject({ hasProject: true, macroEnabled: true, suspicious: false });
	});

	it('gives Word the supplemental data part the spec requires', async () => {
		const { plan, types, rels, parts } = await edited(
			{ mainPart: 'word/document.xml', mainType: DOCX },
			SYNTHETIC_PROJECT,
		);
		expect(plan.extension).toBe('docm');
		expect(contentTypeForPart(types, 'word/document.xml')).toBe(DOCM);
		expect(contentTypeForPart(types, 'word/vbaData.xml')).toBe(VBA_CONTENT_TYPES.wordVbaData);
		expect(decode(parts.get('word/vbaData.xml'))).toContain('wne:vbaSuppData');
		expect(rels('word/_rels/vbaProject.bin.rels')).toEqual([
			{
				id: 'rId1',
				type: VBA_RELATIONSHIP_TYPES.wordVbaData,
				target: 'vbaData.xml',
				mode: 'Internal',
			},
		]);
	});

	it('keeps the kind of a template and a Visio drawing', async () => {
		const potx = await edited(
			{ mainPart: 'ppt/presentation.xml', mainType: POTX },
			SYNTHETIC_PROJECT,
		);
		expect(potx.plan.extension).toBe('potm');
		expect(contentTypeForPart(potx.types, 'ppt/presentation.xml')).toBe(POTM);
		const vsdx = await edited(
			{ mainPart: 'visio/document.xml', mainType: VSDX },
			SYNTHETIC_PROJECT,
		);
		expect(vsdx.plan.extension).toBe('vsdm');
		expect(contentTypeForPart(vsdx.types, 'visio/document.xml')).toBe(VSDM);
		expect(vsdx.parts.get('visio/vbaProject.bin')).toEqual(SYNTHETIC_PROJECT);
	});

	it('replaces an unreferenced project instead of keeping it', async () => {
		const { plan, parts, info } = await edited(
			{ mainPart: 'xl/workbook.xml', mainType: XLSX, unreferencedProject: true },
			OTHER_PROJECT,
		);
		expect(plan.notices.map((notice) => notice.code)).toContain('unreferenced-project-removed');
		// The removed project's name is not reused: a stale relationship could still name it.
		expect(parts.has('xl/vbaProject.bin')).toBe(false);
		expect(parts.get('xl/vbaProject1.bin')).toEqual(OTHER_PROJECT);
		expect(info).toMatchObject({ partName: 'xl/vbaProject1.bin', suspicious: false });
	});
});

describe('replacing a project', () => {
	it('keeps the part and its data, and drops every signature', async () => {
		const { plan, parts, types, rels, info } = await edited(
			{
				mainPart: 'word/document.xml',
				mainType: DOCM,
				project: SYNTHETIC_PROJECT,
				binDefault: true,
				vbaData: true,
				signatures: ['legacy', 'agile', 'v3'],
			},
			OTHER_PROJECT,
		);
		expect(plan.notices.map((notice) => notice.code)).toEqual([
			'signatures-removed',
			'project-replaced',
			'word-vba-data-reset',
		]);
		expect(parts.get('word/vbaProject.bin')).toEqual(OTHER_PROJECT);
		// The old project's event bindings no longer apply: the data part is an empty root again.
		expect(decode(parts.get('word/vbaData.xml'))).not.toContain('wne:mcds');
		expect(decode(parts.get('word/vbaData.xml'))).toContain('<wne:vbaSuppData');
		for (const name of ['vbaProjectSignature', 'vbaProjectSignatureAgile', 'vbaProjectSignatureV3'])
			expect(parts.has(`word/${name}.bin`)).toBe(false);
		expect([...types.overrides.values()].some((type) => type.includes('Signature'))).toBe(false);
		expect(rels('word/_rels/vbaProject.bin.rels').map((rel) => rel.type)).toEqual([
			VBA_RELATIONSHIP_TYPES.wordVbaData,
		]);
		expect(info).toMatchObject({ signed: false, hasProject: true, suspicious: false });
		// The main part's relationships did not change, so they keep their bytes.
		expect(plan.writes.has('word/_rels/document.xml.rels')).toBe(false);
	});

	it('writes the Word data part the caller passes with the new project', async () => {
		const data =
			'<wne:vbaSuppData xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"><wne:mcds/></wne:vbaSuppData>';
		const { plan, parts } = await edited(
			{ mainPart: 'word/document.xml', mainType: DOCM, project: SYNTHETIC_PROJECT, vbaData: true },
			OTHER_PROJECT,
			{ wordVbaData: data },
		);
		expect(plan.notices.map((notice) => notice.code)).not.toContain('word-vba-data-reset');
		expect(decode(parts.get('word/vbaData.xml'))).toBe(data);
	});

	it('refuses a Word data part over the size limit', async () => {
		await expect(
			planVbaProjectEdit(
				mapPackageReader(vbaPackageParts({ mainPart: 'word/document.xml', mainType: DOCX })),
				SYNTHETIC_PROJECT,
				{ maxProjectBytes: 64, wordVbaData: 'x'.repeat(65) },
			),
		).rejects.toMatchObject({ code: 'project-too-large' });
	});

	it('removes the project relationships part once only signatures were in it', async () => {
		const { parts } = await edited(
			{
				mainPart: 'xl/workbook.xml',
				mainType: XLSM,
				project: SYNTHETIC_PROJECT,
				signatures: ['agile'],
			},
			OTHER_PROJECT,
		);
		expect(parts.has('xl/_rels/vbaProject.bin.rels')).toBe(false);
	});

	it('makes a suspicious package macro-enabled only on request', async () => {
		const { plan, types } = await edited(
			{ mainPart: 'xl/workbook.xml', mainType: XLSX, project: SYNTHETIC_PROJECT },
			OTHER_PROJECT,
		);
		expect(plan.notices.map((notice) => notice.code)).toContain('made-macro-enabled');
		expect(contentTypeForPart(types, 'xl/workbook.xml')).toBe(XLSM);
	});
});

describe('removing a project', () => {
	it('turns a .docm back into a .docx', async () => {
		const { plan, parts, types, rels, info } = await edited(
			{
				mainPart: 'word/document.xml',
				mainType: DOCM,
				project: SYNTHETIC_PROJECT,
				binDefault: true,
				vbaData: true,
				signatures: ['v3'],
			},
			null,
		);
		expect(plan.extension).toBe('docx');
		expect(plan.notices.map((notice) => notice.code)).toEqual([
			'signatures-removed',
			'project-removed',
			'made-macro-free',
		]);
		for (const name of [
			'word/vbaProject.bin',
			'word/vbaData.xml',
			'word/vbaProjectSignatureV3.bin',
			'word/_rels/vbaProject.bin.rels',
		])
			expect(parts.has(name), name).toBe(false);
		expect(contentTypeForPart(types, 'word/document.xml')).toBe(DOCX);
		expect([...types.overrides.values()]).not.toContain(VBA_CONTENT_TYPES.wordVbaData);
		expect(types.defaults.has('bin')).toBe(false);
		expect(rels('word/_rels/document.xml.rels').map((rel) => rel.type)).toEqual(['urn:test:other']);
		expect(info.hasMacros).toBe(false);
	});

	it('keeps an add-in macro-enabled', async () => {
		const { plan, types } = await edited(
			{ mainPart: 'xl/workbook.xml', mainType: XLAM, project: SYNTHETIC_PROJECT },
			null,
		);
		expect(plan.extension).toBe('xlam');
		expect(plan.notices.map((notice) => notice.code)).toContain('kept-macro-enabled-add-in');
		expect(contentTypeForPart(types, 'xl/workbook.xml')).toBe(XLAM);
	});

	it('treats another part the .bin default types as a project, removing it and the default', async () => {
		const source = vbaPackageParts({
			mainPart: 'xl/workbook.xml',
			mainType: XLSM,
			project: SYNTHETIC_PROJECT,
			binDefault: true,
		});
		// Typed a VBA project by the default and related by nothing: an unreferenced project.
		source.set('xl/embeddings/oleObject1.bin', Uint8Array.of(1));
		const plan = await planVbaProjectEdit(mapPackageReader(source), null);
		expect(plan.removes).toContain('xl/embeddings/oleObject1.bin');
		expect(plan.notices.map((notice) => notice.code)).toContain('unreferenced-project-removed');
		const types = parseContentTypes(plan.writes.get('[Content_Types].xml') as string);
		expect(types.defaults.has('bin')).toBe(false);
	});

	it('drops a suspicious project without changing a macro-free type', async () => {
		const { plan, parts, types } = await edited(
			{ mainPart: 'xl/workbook.xml', mainType: XLSX, project: SYNTHETIC_PROJECT },
			null,
		);
		expect(plan.extension).toBe('xlsx');
		expect(parts.has('xl/vbaProject.bin')).toBe(false);
		expect(contentTypeForPart(types, 'xl/workbook.xml')).toBe(XLSX);
	});
});

describe('guards', () => {
	it('refuses a package without an Office main part', async () => {
		const parts = new Map<string, string>([['[Content_Types].xml', '<Types/>']]);
		await expect(
			planVbaProjectEdit(mapPackageReader(parts), SYNTHETIC_PROJECT),
		).rejects.toBeInstanceOf(VbaPackageError);
	});

	it('refuses a project over the size limit', async () => {
		const parts = vbaPackageParts({ mainPart: 'xl/workbook.xml', mainType: XLSX });
		await expect(
			planVbaProjectEdit(mapPackageReader(parts), new Uint8Array(16), { maxProjectBytes: 8 }),
		).rejects.toMatchObject({ code: 'project-too-large' });
	});
});

describe('setVbaProjectInPackage', () => {
	it('edits package bytes and copies the untouched entries', async () => {
		const zip = new JSZip();
		for (const [name, data] of vbaPackageParts({ mainPart: 'xl/workbook.xml', mainType: XLSX }))
			zip.file(name, data);
		const input = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
		const { bytes, edit } = await setVbaProjectInPackage(input, SYNTHETIC_PROJECT);
		expect(edit.extension).toBe('xlsm');
		const out = await JSZip.loadAsync(bytes);
		expect(await out.file('xl/vbaProject.bin')!.async('uint8array')).toEqual(SYNTHETIC_PROJECT);
		expect(await out.file('xl/other.xml')!.async('string')).toContain('<other/>');
		const removed = await setVbaProjectInPackage(bytes, null);
		expect(removed.edit.extension).toBe('xlsx');
		expect((await JSZip.loadAsync(removed.bytes)).file('xl/vbaProject.bin')).toBeNull();
	});
});

describe('cost', () => {
	it('plans the removal of thousands of stray projects in linear time', async () => {
		const parts = vbaPackageParts({ mainPart: 'xl/workbook.xml', mainType: XLSM });
		let overrides = '';
		for (let i = 0; i < 6000; i++) {
			parts.set(`x${i}/vbaProject.bin`, Uint8Array.of(1));
			overrides += `<Override PartName="/x${i}/vbaProject.bin" ContentType="${VBA_CONTENT_TYPES.vbaProject}"/>`;
		}
		const types = parts.get('[Content_Types].xml') as string;
		parts.set('[Content_Types].xml', types.replace('</Types>', `${overrides}</Types>`));
		const started = performance.now();
		const plan = await planVbaProjectEdit(mapPackageReader(parts), null);
		expect(plan.removes.size).toBe(6000);
		// The quadratic planner took about 10 s here.
		expect(performance.now() - started).toBeLessThan(3000);
	});
});

describe('macro sheets', () => {
	it('refuses to add a project that would make undeclared macro sheets runnable', async () => {
		const parts = vbaPackageParts({ mainPart: 'xl/workbook.xml', mainType: XLSX });
		parts.set('xl/macrosheets/sheet1.xml', '<xm:macrosheet/>');
		const rels = parts.get('xl/_rels/workbook.xml.rels') as string;
		parts.set(
			'xl/_rels/workbook.xml.rels',
			rels.replace(
				'</Relationships>',
				`<Relationship Id="rId70" Type="${VBA_RELATIONSHIP_TYPES.xlIntlMacrosheet}" Target="macrosheets/sheet1.xml"/></Relationships>`,
			),
		);
		await expect(
			planVbaProjectEdit(mapPackageReader(parts), SYNTHETIC_PROJECT),
		).rejects.toMatchObject({ code: 'untrusted-macro-sheets' });
	});
});
