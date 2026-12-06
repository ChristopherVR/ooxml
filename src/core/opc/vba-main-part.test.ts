// The main part macros are trusted from is the package's one main part, and only when the product
// loaded that part; its content type compares as a media type (case and parameters ignored).
import { describe, expect, it } from 'vitest';
import { SYNTHETIC_PROJECT, vbaPackageParts } from './__fixtures__/vba-packages';
import { officeMainType } from './vba-content-types';
import { planVbaProjectEdit } from './vba-edit';
import { inspectVbaPackage, mapPackageReader } from './vba-part';

const XLSM = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const OFFICE_DOCUMENT =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** A plain workbook whose own rels relate a project, and whose root points `rootTargets` at. */
function ghostWorkbook(rootTargets: string[]): Map<string, Uint8Array | string> {
	const parts = vbaPackageParts({
		mainPart: 'xl/workbook.xml',
		mainType: XLSX,
		project: SYNTHETIC_PROJECT,
		binDefault: true,
	});
	const ghostRels = `<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${VBA_REL}" Target="vbaProject.bin"/></Relationships>`;
	parts.set('xl/_rels/ghost.xml.rels', ghostRels);
	parts.set(
		'[Content_Types].xml',
		(parts.get('[Content_Types].xml') as string).replace(
			'</Types>',
			`<Override PartName="/xl/ghost.xml" ContentType="${XLSM}"/></Types>`,
		),
	);
	parts.set(
		'_rels/.rels',
		`<Relationships xmlns="${RELS}">${rootTargets
			.map((target, i) => `<Relationship Id="rId${i + 1}" Type="${OFFICE_DOCUMENT}" ${target}/>`)
			.join('')}</Relationships>`,
	);
	return parts;
}

describe('the main part macros are trusted from', () => {
	const cases: [string, string[]][] = [
		['an absent main part', ['Target="xl/ghost.xml"']],
		['two main part relationships', ['Target="xl/ghost.xml"', 'Target="xl/workbook.xml"']],
		[
			'an external main part relationship',
			['Target="https://example.invalid/w.xml" TargetMode="External"', 'Target="xl/ghost.xml"'],
		],
	];
	for (const [name, targets] of cases)
		it(`is none for ${name}, so nothing is macro-enabled`, async () => {
			const reader = mapPackageReader(ghostWorkbook(targets));
			const info = await inspectVbaPackage(reader);
			expect(info.mainPart).toBeUndefined();
			expect(info.macroEnabled).toBe(false);
			expect(info.trusted).toBe(false);
			// The workbook part a loader falls back to is never the trusted one.
			const loaded = await inspectVbaPackage(reader, 'xl/workbook.xml');
			expect(loaded).toMatchObject({ hasProject: true, trusted: false, isPackageMain: false });
			expect(loaded.suspicion).toEqual(['main-part-mismatch', 'not-macro-enabled']);
		});

	it('trusts the loaded part only when it is the package main part', async () => {
		const parts = vbaPackageParts({
			mainPart: 'xl/workbook.xml',
			mainType: XLSM,
			project: SYNTHETIC_PROJECT,
		});
		const reader = mapPackageReader(parts);
		expect((await inspectVbaPackage(reader, 'XL/Workbook.xml')).trusted).toBe(true);
		parts.set('xl/other.xml', '<other/>');
		expect(await inspectVbaPackage(reader, 'xl/other.xml')).toMatchObject({ trusted: false });
	});

	it('adds a project only to a main part, making the loaded part the main part first', async () => {
		const reader = mapPackageReader(ghostWorkbook(['Target="xl/ghost.xml"']));
		await expect(planVbaProjectEdit(reader, SYNTHETIC_PROJECT)).rejects.toMatchObject({
			code: 'not-office-package',
		});
		const edit = await planVbaProjectEdit(reader, SYNTHETIC_PROJECT, {
			mainPart: 'xl/workbook.xml',
		});
		const root = edit.writes.get('_rels/.rels') as string;
		expect(root.match(/officeDocument"/g)).toHaveLength(1);
		expect(root).toContain('Target="xl/workbook.xml"');
		expect(edit.writes.get('xl/_rels/ghost.xml.rels') ?? '').not.toContain(VBA_REL);
		expect(edit.notices.map(({ code }) => code)).toContain('main-part-restored');
	});

	it('removes a project related from the loaded part when the package has no main part', async () => {
		const reader = mapPackageReader(ghostWorkbook(['Target="xl/ghost.xml"']));
		const edit = await planVbaProjectEdit(reader, null, { mainPart: 'xl/workbook.xml' });
		expect([...edit.removes]).toContain('xl/vbaProject.bin');
		expect(edit.writes.get('xl/_rels/workbook.xml.rels')).not.toContain(VBA_REL);
		expect(edit.writes.get('[Content_Types].xml')).not.toContain('vbaProject');
		expect(edit.mainContentType).toBe(XLSX);
	});
});

describe('main content types compare as Office compares them', () => {
	it('ignores ASCII case and nothing else', () => {
		for (const type of [XLSM.toLowerCase(), XLSM.toUpperCase()])
			expect(officeMainType(type)).toMatchObject({ product: 'excel', macroEnabled: true });
		expect(officeMainType(XLSX.toUpperCase())?.macroEnabled).toBe(false);
		// Office refuses a main type with parameters or padding, so it is no known type.
		for (const type of [`${XLSM}; v=1`, ` ${XLSM} `, `${XLSM};charset=utf-8`])
			expect(officeMainType(type)).toBeUndefined();
	});

	it('trusts a lower-cased macro-enabled type, and replaces and removes under it', async () => {
		const reader = mapPackageReader(
			vbaPackageParts({
				mainPart: 'xl/workbook.xml',
				mainType: XLSM.toLowerCase(),
				project: SYNTHETIC_PROJECT,
			}),
		);
		expect((await inspectVbaPackage(reader)).trusted).toBe(true);
		const replaced = await planVbaProjectEdit(reader, SYNTHETIC_PROJECT);
		expect(replaced.extension).toBe('xlsm');
		const removed = await planVbaProjectEdit(reader, null);
		expect(removed.mainContentType).toBe(XLSX);
	});

	it('removes a project from a package whose main type Office does not define', async () => {
		const reader = mapPackageReader(
			vbaPackageParts({
				mainPart: 'xl/workbook.xml',
				mainType: 'application/x-unknown+xml',
				project: SYNTHETIC_PROJECT,
			}),
		);
		const edit = await planVbaProjectEdit(reader, null);
		expect([...edit.removes]).toContain('xl/vbaProject.bin');
		expect(edit.mainContentType).toBe('application/x-unknown+xml');
		expect(edit.extension).toBeUndefined();
	});

	it('drops a default of any extension that typed the removed project', async () => {
		const parts = vbaPackageParts({ mainPart: 'xl/workbook.xml', mainType: XLSX });
		parts.set('xl/media/evil.dat', SYNTHETIC_PROJECT);
		parts.set(
			'[Content_Types].xml',
			(parts.get('[Content_Types].xml') as string).replace(
				'</Types>',
				'<Default Extension="dat" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
			),
		);
		parts.set(
			'xl/_rels/workbook.xml.rels',
			(parts.get('xl/_rels/workbook.xml.rels') as string).replace(
				'</Relationships>',
				`<Relationship Id="rId9" Type="${VBA_REL}" Target="media/evil.dat"/></Relationships>`,
			),
		);
		const edit = await planVbaProjectEdit(mapPackageReader(parts), null);
		expect([...edit.removes]).toContain('xl/media/evil.dat');
		expect(edit.writes.get('[Content_Types].xml')).not.toContain('Extension="dat"');
	});
});
