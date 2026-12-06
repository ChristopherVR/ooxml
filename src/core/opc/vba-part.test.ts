import { describe, expect, it } from 'vitest';
import { SYNTHETIC_PROJECT, vbaPackageParts } from './__fixtures__/vba-packages';
import { isMacroEnabledMainType, officeFileExtension, officeMainType } from './vba-content-types';
import { inspectVbaPackage, mapPackageReader, vbaDescriptor } from './vba-part';

const XLSM = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
const DOCM = 'application/vnd.ms-word.document.macroEnabled.main+xml';

const inspect = (fixture: Parameters<typeof vbaPackageParts>[0]) =>
	inspectVbaPackage(mapPackageReader(vbaPackageParts(fixture)));

describe('Office main content types', () => {
	it('pairs every macro-free kind with its macro-enabled form and extension', () => {
		const pairs: [string, string, string][] = [
			[
				'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml',
				'dotx',
				'dotm',
			],
			[
				'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml',
				'xltx',
				'xltm',
			],
			[
				'application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml',
				'ppsx',
				'ppsm',
			],
			[
				'application/vnd.openxmlformats-officedocument.presentationml.template.main+xml',
				'potx',
				'potm',
			],
			['application/vnd.ms-visio.stencil.main+xml', 'vssx', 'vssm'],
		];
		for (const [type, free, macro] of pairs) {
			const kind = officeMainType(type);
			expect(kind?.macroEnabled).toBe(false);
			expect(officeFileExtension(type)).toBe(free);
			expect(officeFileExtension(kind?.macroType)).toBe(macro);
			expect(officeMainType(kind?.macroType)?.macroFreeType).toBe(type);
		}
		expect(
			officeMainType('application/vnd.ms-word.template.macroEnabledTemplate.main+xml'),
		).toMatchObject({
			product: 'word',
			kind: 'template',
			extension: 'dotm',
		});
	});

	it('knows add-ins only in their macro-enabled form', () => {
		const xlam = officeMainType('application/vnd.ms-excel.addin.macroEnabled.main+xml');
		expect(xlam).toMatchObject({
			product: 'excel',
			kind: 'addin',
			extension: 'xlam',
			macroEnabled: true,
		});
		expect(xlam?.macroFreeType).toBeUndefined();
		expect(officeFileExtension('application/vnd.ms-powerpoint.addin.macroEnabled.main+xml')).toBe(
			'ppam',
		);
		expect(isMacroEnabledMainType('text/plain')).toBe(false);
	});
});

describe('inspectVbaPackage', () => {
	it('finds the project through the main part relationship', async () => {
		const info = await inspect({
			mainPart: 'xl/workbook.xml',
			mainType: XLSM,
			project: SYNTHETIC_PROJECT,
		});
		expect(info).toMatchObject({
			hasProject: true,
			partName: 'xl/vbaProject.bin',
			macroEnabled: true,
			product: 'excel',
			kind: 'document',
			signed: false,
			suspicious: false,
			hasMacros: true,
		});
	});

	it('reports a package without macros as such', async () => {
		const info = await inspect({ mainPart: 'xl/workbook.xml', mainType: XLSX });
		expect(info.hasMacros).toBe(false);
		expect(vbaDescriptor(info)).toBeUndefined();
	});

	it('lists the data part and every kind of signature', async () => {
		const info = await inspect({
			mainPart: 'word/document.xml',
			mainType: DOCM,
			project: SYNTHETIC_PROJECT,
			vbaData: true,
			signatures: ['legacy', 'agile', 'v3'],
		});
		expect(info.signed).toBe(true);
		expect(info.dataParts).toEqual(['word/vbaData.xml']);
		expect(info.signatureParts).toEqual([
			'word/vbaProjectSignature.bin',
			'word/vbaProjectSignatureAgile.bin',
			'word/vbaProjectSignatureV3.bin',
		]);
		expect(vbaDescriptor(info)?.relatedParts).toHaveLength(4);
	});

	it('flags a project in a package that does not advertise macros', async () => {
		const info = await inspect({
			mainPart: 'xl/workbook.xml',
			mainType: XLSX,
			project: SYNTHETIC_PROJECT,
		});
		expect(info.hasProject).toBe(true);
		expect(info.suspicious).toBe(true);
		expect(info.suspicion).toEqual(['not-macro-enabled']);
		expect(vbaDescriptor(info)).toMatchObject({
			hasProject: true,
			suspicious: true,
			macroEnabled: false,
		});
	});

	it('flags a project part nothing relates to', async () => {
		const info = await inspect({
			mainPart: 'ppt/presentation.xml',
			mainType: 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml',
			project: SYNTHETIC_PROJECT,
			related: false,
		});
		expect(info.hasProject).toBe(false);
		expect(info.unreferencedProjects).toEqual(['ppt/vbaProject.bin']);
		expect(info.suspicion).toEqual(['unreferenced-project']);
	});

	it('matches part names case-insensitively', async () => {
		const parts = vbaPackageParts({
			mainPart: 'xl/workbook.xml',
			mainType: XLSM,
			project: SYNTHETIC_PROJECT,
		});
		const bytes = parts.get('xl/vbaProject.bin')!;
		parts.delete('xl/vbaProject.bin');
		parts.set('xl/VBAPROJECT.BIN', bytes);
		const info = await inspectVbaPackage(mapPackageReader(parts));
		expect(info.partName).toBe('xl/VBAPROJECT.BIN');
		expect(info.suspicious).toBe(false);
	});
});

describe('trusted projects', () => {
	const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
	const SIG_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature';
	const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
	const xlsm = () =>
		vbaPackageParts({ mainPart: 'xl/workbook.xml', mainType: XLSM, project: SYNTHETIC_PROJECT });
	const relate = (parts: Map<string, Uint8Array | string>, item: string, xml: string) =>
		parts.set(
			item,
			(parts.get(item) as string).replace('</Relationships>', `${xml}</Relationships>`),
		);

	it('trusts one present project of a macro-enabled package', async () => {
		const info = await inspectVbaPackage(mapPackageReader(xlsm()));
		expect(info.trusted).toBe(true);
		expect(vbaDescriptor(info)).toMatchObject({ trusted: true, macroSheets: false });
	});

	it('never trusts an external or dangling project relationship', async () => {
		for (const target of ['https://example.invalid/p.bin" TargetMode="External', 'missing.bin']) {
			const parts = xlsm();
			relate(
				parts,
				'xl/_rels/workbook.xml.rels',
				`<Relationship Id="rId77" Type="${VBA_REL}" Target="${target}"/>`,
			);
			const info = await inspectVbaPackage(mapPackageReader(parts));
			expect(info.trusted).toBe(false);
			expect(info.suspicion).toContain('unresolved-project');
		}
		const parts = vbaPackageParts({ mainPart: 'xl/workbook.xml', mainType: XLSX });
		relate(
			parts,
			'xl/_rels/workbook.xml.rels',
			`<Relationship Id="rId77" Type="${VBA_REL}" Target="https://example.invalid/p.bin" TargetMode="External"/>`,
		);
		const info = await inspectVbaPackage(mapPackageReader(parts));
		expect(vbaDescriptor(info)).toMatchObject({ hasProject: false, suspicious: true });
	});

	it('records relationships that do not parse instead of failing the load', async () => {
		const parts = xlsm();
		parts.set(
			'xl/_rels/vbaProject.bin.rels',
			`<Relationships xmlns="${RELS}"><Relationship Id="rId1" `,
		);
		const info = await inspectVbaPackage(mapPackageReader(parts));
		expect(info.trusted).toBe(false);
		expect(info.suspicion).toContain('malformed-relationships');
	});

	it('finds the signatures of every related project', async () => {
		const parts = xlsm();
		parts.set('xl/second.bin', SYNTHETIC_PROJECT);
		parts.set('xl/secondSignature.bin', Uint8Array.of(0x30));
		relate(
			parts,
			'xl/_rels/workbook.xml.rels',
			`<Relationship Id="rId78" Type="${VBA_REL}" Target="second.bin"/>`,
		);
		parts.set(
			'xl/_rels/second.bin.rels',
			`<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${SIG_REL}" Target="secondSignature.bin"/></Relationships>`,
		);
		const info = await inspectVbaPackage(mapPackageReader(parts));
		expect(info.trusted).toBe(false);
		expect(info.suspicion).toContain('multiple-projects');
		expect(info.signatureParts).toEqual(['xl/secondSignature.bin']);
	});
});
