import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { getValue, putCell } from '../../xlsx/cells';
import { loadOds } from '../../xlsx/ods';
import { saveOds } from '../../xlsx/ods/write';
import { createWorkbook } from '../../xlsx/workbook';
import { buildBasicPackage, buildBasicWorkbook } from '../test-support/basic-package';
import {
	calcVbaHost,
	inspectBasicVbaProject,
	listOpenDocumentBasicModules,
	VbaHostObjects,
	VbaRunner,
} from './index';
import { channel } from './test-channel';

const calc = 'spreadsheet';
const selection = [{ name: 'Entry' }];
const plain = `REM Option VBASupport 1
Option Compatible
Option Explicit
Public Sub Hello()
Debug.Print "Option VBASupport 1"
End Sub
Private Sub PrivateHelper()
End Sub
Public Function Echo(ByVal value As String) As String
Echo = value
End Function`;

it('offers no names for a spreadsheet without a Basic catalog', async () => {
	const bytes = await saveOds(createWorkbook());
	expect(await listOpenDocumentBasicModules(bytes, calc)).toEqual([]);
	await expect(inspectBasicVbaProject(bytes, calc, selection)).rejects.toThrow(/listed/);
});

it('lists names using metadata only and never reads an unselected invalid module', async () => {
	const bytes = await buildBasicPackage(calc, {
		Standard: { Entry: plain, Broken: null },
		Reports: { Helpers: null },
	});
	expect(await listOpenDocumentBasicModules(bytes, calc)).toEqual([
		{ library: 'Standard', name: 'Entry' },
		{ library: 'Standard', name: 'Broken' },
		{ library: 'Reports', name: 'Helpers' },
	]);
	const project = await inspectBasicVbaProject(bytes, calc, selection);
	expect(project.projectName).toBe('Standard');
	expect(project.module('eNtRy')).toEqual({
		name: 'Entry',
		library: 'Standard',
		dialect: 'basic',
		kind: 'standard',
		code: plain,
		readOnly: true,
		attributes: [],
	});
	expect(project.module('Broken')).toBeUndefined();
	expect(project.procedures('Broken')).toEqual([]);
	expect(project.procedures('ENTRY').map((p) => [p.name, p.scope, p.line])).toEqual([
		['Hello', 'Public', 4],
		['PrivateHelper', 'Private', 7],
		['Echo', 'Public', 9],
	]);
	expect(project.macros().map((m) => m.qualifiedName)).toEqual(['Entry.Hello']);
	expect(Object.isFrozen(project.modules()[0])).toBe(true);
	expect(Object.isFrozen(project.procedures('Entry'))).toBe(true);
	expect(Object.isFrozen(project.runnableModules()[0])).toBe(true);
	await expect(inspectBasicVbaProject(bytes, calc, [{ name: 'Broken' }])).rejects.toThrow();
});

it('previews both original sources and only writes B2 after an explicit worker invocation', async () => {
	const bytes = await buildBasicWorkbook();
	const names = await listOpenDocumentBasicModules(bytes, calc);
	expect(names).toEqual([
		{ name: 'Entry', library: 'Standard' },
		{ name: 'Helpers', library: 'Reports' },
	]);
	const sheet = (await loadOds(bytes)).sheets[0]!;
	const project = await inspectBasicVbaProject(bytes, calc, names);
	expect(project.name).toBe('Basic');
	expect(project.projectName).toBeUndefined();
	expect(project.macros().map((m) => m.qualifiedName)).toEqual([
		'Entry.WriteName',
		'Helpers.WriteFromVba',
	]);
	expect(project.modules().map((m) => m.dialect)).toEqual(['basic', 'vba']);
	expect(project.module('Helpers')!.code).toMatch(/^Option VBASupport 1/);
	expect(project.runnableModules()[1]!.source).toMatch(/^'ption VBASupport 1/);
	expect(project.procedures('Helpers')[0]?.line).toBe(2);
	const objects = new VbaHostObjects();
	const host = calcVbaHost({
		name: () => 'Imported.ods',
		activeSheet: () => 0,
		readOnly: () => false,
		sheets: () => [
			{
				name: sheet.name,
				read: (r, c) => getValue(sheet, r, c) ?? null,
				write: ({ start }, values) =>
					putCell(sheet, start.row, start.col, { value: values[0]![0]! }),
			},
		],
	})(objects);
	const runner = new VbaRunner({ objects, start: channel });
	try {
		expect(
			(await runner.load({ ...host, modules: project.runnableModules() })).diagnostics,
		).toEqual([]);
		expect(sheet.rows.get(1)?.get(1)).toBeUndefined();
		expect(await runner.run('Entry.WriteName')).toMatchObject({ ok: true });
		expect(getValue(sheet, 1, 1)).toBe('Hello Calc');
		expect(await runner.run('Helpers.WriteFromVba')).toMatchObject({ ok: true });
		expect(getValue(sheet, 1, 1)).toBe('Hello VBA');
	} finally {
		runner.dispose();
	}
});

it.each([
	["' Option VBASupport 1", 'basic'],
	["Option VBASupport 0 'plain", 'basic'],
	["\ufeffOption Explicit\nOption VBASupport 1 'yes", 'vba'],
	['Option Compare Text\nOPTION VBASUPPORT 1', 'vba'],
	['Option Compatible', 'basic'],
] as const)('detects the exact header %s', async (header, dialect) => {
	const source = header + '\nSub Main()\nEnd Sub';
	const bytes = await buildBasicPackage(calc, { Standard: { Entry: source } });
	const project = await inspectBasicVbaProject(bytes, calc, selection);
	expect(project.modules()[0]).toMatchObject({ dialect, code: source });
});

it.each([
	'Option VBASupport 10',
	'Option VBASupport',
	'Dim item As String\nOption VBASupport 1',
	'#If False Then\nOption VBASupport 1\n#End If',
	'Option Compatible\nOption Compatible',
	'Option Compatible 1',
	'Option VBASupport 1: Stop',
	'Option VBASupport 1\nOption VBASupport 0',
	'Option VBASupport 0\nOption VBASupport 0',
	'Option Compatible\nOption VBASupport 1',
])('rejects ambiguous or invalid %s', async (header) => {
	const bytes = await buildBasicPackage(calc, {
		Standard: { Entry: header + '\nSub Main()\nEnd Sub' },
	});
	await expect(inspectBasicVbaProject(bytes, calc, selection)).rejects.toThrow(/Option/);
});

const catalog = 'Basic/script-lc.xml';
const list = 'Basic/Standard/script-lb.xml';
async function modify(path: string, from: string, to: string) {
	const zip = await JSZip.loadAsync(
		await buildBasicPackage(calc, { Standard: { Entry: plain }, Reports: { Helpers: plain } }),
	);
	const xml = await zip.file(path)!.async('string');
	expect(xml).toContain(from);
	zip.file(path, xml.replace(from, to));
	return zip.generateAsync({ type: 'uint8array' });
}

it.each([
	[catalog, 'link="false"', 'link="true"'],
	[catalog, 'link="false"', 'link="false" xlink:href="file:///outside"'],
	[list, 'readonly="false"', 'readonly="true"'],
	[list, 'passwordprotected="false"', 'passwordprotected="true"'],
	[list, 'name="Entry"', 'name="Entry" xlink:href="file:///outside"'],
] as const)('omits inaccessible %s %s and refuses explicit selection', async (path, from, to) => {
	const bytes = await modify(path, from, to);
	expect(await listOpenDocumentBasicModules(bytes, calc)).toEqual([
		{ library: 'Reports', name: 'Helpers' },
	]);
	await expect(inspectBasicVbaProject(bytes, calc, selection)).rejects.toThrow();
});

it('rejects signed packages, encrypted manifests, duplicate library indexes and excessive selections', async () => {
	const original = await buildBasicPackage(calc, { Standard: { Entry: plain } });
	const zip = await JSZip.loadAsync(original);
	zip.file('META-INF/macrosignatures.xml', 'signature');
	for (const bytes of [
		await zip.generateAsync({ type: 'uint8array' }),
		await modify(
			'META-INF/manifest.xml',
			'</manifest:manifest>',
			'<manifest:encrypted-key/></manifest:manifest>',
		),
		await modify(
			'META-INF/manifest.xml',
			'</manifest:manifest>',
			'<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/></manifest:manifest>',
		),
		await modify(catalog, 'name="Reports"', 'name="standard"'),
		await modify(
			list,
			'</library:library>',
			'<library:element library:name="eNtRy"/></library:library>',
		),
	]) {
		await expect(listOpenDocumentBasicModules(bytes, calc)).rejects.toThrow();
		await expect(inspectBasicVbaProject(bytes, calc, selection)).rejects.toThrow();
	}
	await expect(
		listOpenDocumentBasicModules(original, calc, { maxInputBytes: 32 }),
	).rejects.toThrow();
	await expect(
		inspectBasicVbaProject(original, calc, Array(1025).fill(selection[0])),
	).rejects.toThrow(/bounded/);
	await expect(inspectBasicVbaProject(original, calc, [])).rejects.toThrow(/non-empty/);
});
