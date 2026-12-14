import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { BasicDocumentKind } from '../basic-source';
import {
	calcVbaHost,
	impressVbaHost,
	plainBasicModule,
	readBasicVbaProject,
	VbaHostObjects,
	VbaRunner,
	writerVbaHost,
	type VbaOfficeHost,
} from './index';
import { channel } from './test-channel';

const main = `Option VBASupport 1
Option Explicit
Function Report() As String
Dim names As Variant
If ThisComponent.supportsService("com.sun.star.sheet.SpreadsheetDocument") Then
names = ThisComponent.Sheets.getElementNames()
Report = reports.Helpers.LabelFor(names(1))
ElseIf ThisComponent.supportsService("com.sun.star.text.TextDocument") Then
Report = Helpers.LabelFor(ThisComponent.Text.String)
ElseIf ThisComponent.supportsService("com.sun.star.presentation.PresentationDocument") Then
names = ThisComponent.DrawPages.ElementNames
Report = Reports.HELPERS.LabelFor(names(0))
End If
End Function
Function Shadow(ByVal Reports As Object) As String
Shadow = Reports.Helpers.LabelFor("local")
End Function
Function Services() As Variant
Services = ThisComponent.getSupportedServiceNames()
End Function
Sub NoService()
ThisComponent.createInstance "com.sun.star.frame.Desktop"
End Sub`;
const helper = `Option Explicit
Option VBASupport 1
Public Function LabelFor(ByVal item As String) As String
LabelFor = "Selected " & item
End Function`;
const selected = [{ name: 'Entry' }, { library: 'Reports', name: 'Helpers' }];

async function fixture(kind: BasicDocumentKind, tools = helper) {
	const zip = new JSZip();
	const mime = 'application/vnd.oasis.opendocument.' + kind;
	zip.file('mimetype', mime, { compression: 'STORE' });
	zip.file('content.xml', '<document/>');
	const lib = 'xmlns:library="http://openoffice.org/2000/library"';
	const refs: string[] = [];
	const part = (path: string, body: string) => {
		zip.file(path, body);
		refs.push(`<manifest:file-entry manifest:full-path="${path}" manifest:media-type="text/xml"/>`);
	};
	const catalog: string[] = [];
	for (const [library, name, source] of [
		['Standard', 'Entry', main],
		['Reports', 'Helpers', tools],
	] as const) {
		const folder = 'Basic/' + library + '/';
		catalog.push(`<library:library library:name="${library}" library:link="false"/>`);
		part(
			folder + 'script-lb.xml',
			`<library:library ${lib} library:name="${library}" library:readonly="false" library:passwordprotected="false"><library:element library:name="${name}"/><library:element library:name="Ignore"/></library:library>`,
		);
		part(
			folder + name + '.xml',
			`<script:module xmlns:script="http://openoffice.org/2000/script" script:name="${name}" script:language="StarBasic"><![CDATA[${source}]]></script:module>`,
		);
		part(folder + 'Ignore.xml', 'not a module');
	}
	part('Basic/script-lc.xml', `<library:libraries ${lib}>${catalog.join('')}</library:libraries>`);
	zip.file(
		'META-INF/manifest.xml',
		`<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="${mime}"/>${refs.join('')}</manifest:manifest>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const sheets = (names: string[]) =>
	calcVbaHost({
		name: () => 'Test.ods',
		activeSheet: () => 0,
		readOnly: () => true,
		sheets: () =>
			names.map((name) => ({
				name,
				read: () => null,
				write: () => {
					throw new Error('read-only');
				},
			})),
	});
const cases: [BasicDocumentKind, VbaOfficeHost, string, string][] = [
	['spreadsheet', sheets(['Sales', 'Expenses']), 'Expenses', 'sheet.SpreadsheetDocument'],
	[
		'text',
		writerVbaHost({ name: () => 'Test.odt', text: () => 'Heading\r' }),
		'Heading',
		'text.TextDocument',
	],
	[
		'presentation',
		impressVbaHost({ name: () => 'Test.odp', pages: () => [{ name: 'Intro', shapes: [] }] }),
		'Intro',
		'presentation.PresentationDocument',
	],
];

describe('explicit modules from OpenDocument Basic libraries', () => {
	it('rebinds a Variant between object and scalar values while VBA keeps default member semantics', async () => {
		const source = `Option VBASupport 0
Function Start() As String
    Dim slot As Variant
    doc = ThisComponent
    slot = doc.Sheets.getByIndex(1)
    Start = slot.Name
    slot = " label"
    Start = Start & slot
End Function`;
		const plain = plainBasicModule('Plain', source);
		const standard = {
			name: 'VbaTest',
			kind: 'standard' as const,
			source: `Function ReadDefault() As Boolean
    Dim v As Variant
    v = Range("A1")
    ReadDefault = IsEmpty(v)
End Function`,
		};
		const objects = new VbaHostObjects();
		const runner = new VbaRunner({ objects, start: channel });
		try {
			const loaded = await runner.load({
				...sheets(['Sales', 'Expenses'])(objects),
				modules: [plain, standard],
			});
			expect(loaded.diagnostics).toEqual([]);
			expect(await runner.run('Plain.Start')).toMatchObject({
				ok: true,
				value: { t: 'string', v: 'Expenses label' },
			});
			expect(await runner.run('VbaTest.ReadDefault')).toMatchObject({
				ok: true,
				value: { t: 'boolean', v: true },
			});
			expect(plain.source).toBe(source);
		} finally {
			runner.dispose();
		}
	});

	it('runs an explicitly selected plain Basic library with implicit object assignment', async () => {
		const source = [
			'REM  *****  BASIC  *****',
			'Option VBASupport 0',
			'Option Explicit',
			'Dim sheet As Object',
			'Function Report() As String',
			'Dim doc As Object',
			'doc = Reports.Helpers.DocumentRef() : sheet = doc.Sheets.getByIndex(1)',
			'Report = sheet.Name & " doc = ThisComponent" \' sheet = Nothing',
			'End Function',
			'Public Function DocumentRef() As Object',
			'DocumentRef = ThisComponent',
			'End Function',
		].join('\n');
		const bytes = await fixture('spreadsheet', source);
		const project = await readBasicVbaProject(bytes, 'spreadsheet', [
			{ name: 'Helpers', library: 'Reports', dialect: 'basic' },
		]);
		expect(project.modules[0]?.source).toBe(source);
		const objects = new VbaHostObjects();
		const runner = new VbaRunner({ objects, start: channel });
		try {
			const loaded = await runner.load({ ...sheets(['Sales', 'Expenses'])(objects), ...project });
			expect(loaded.diagnostics).toEqual([]);
			expect(await runner.run('Helpers.Report')).toMatchObject({
				ok: true,
				value: { t: 'string', v: 'Expenses doc = ThisComponent' },
			});
			expect(project.modules[0]?.source).toBe(source);
		} finally {
			runner.dispose();
		}
	});

	it('keeps scalar shadowing, object returns, nested blocks and explicit Set separate', async () => {
		const m = plainBasicModule(
			'Plain',
			`Option Explicit
Dim doc As Object
Function DocumentRef() As Object
    DocumentRef = ThisComponent
End Function
Function Main() As String
    Dim doc As String
    Dim d As Object, t As Object
    Set d = DocumentRef()
    If Not d Is Nothing Then
        t = d.Text
    End If
    doc = t.String
    Main = doc
End Function`,
		);
		const objects = new VbaHostObjects();
		const runner = new VbaRunner({ objects, start: channel });
		try {
			const bindings = writerVbaHost({ name: () => 'Example.odt', text: () => 'Heading\r' })(
				objects,
			);
			const loaded = await runner.load({ ...bindings, modules: [m] });
			expect(loaded.diagnostics).toEqual([]);
			expect(await runner.run('Plain.Main')).toMatchObject({
				ok: true,
				value: { t: 'string', v: 'Heading' },
			});
			expect(() => plainBasicModule('Other', main)).toThrow(/VBASupport/);
		} finally {
			runner.dispose();
		}
	});

	it.each(cases)(
		'compiles and calls only the selected modules on %s',
		async (kind, bind, expected, service) => {
			const source = await fixture(kind);
			const project = await readBasicVbaProject(source, kind, selected);
			expect(project.modules.map((m) => m.name)).toEqual(['Entry', 'Helpers']);
			const objects = new VbaHostObjects();
			const runner = new VbaRunner({ objects, start: channel });
			try {
				const load = await runner.load({ ...bind(objects), ...project });
				expect(load.diagnostics).toEqual([]);
				expect(await runner.run('standard.Entry.Report')).toMatchObject({
					value: { t: 'string', v: 'Selected ' + expected },
				});
				expect(await runner.run('Entry.Services')).toMatchObject({
					value: {
						t: 'array',
						bounds: [[0, 0]],
						items: [{ t: 'string', v: 'com.sun.star.' + service }],
					},
				});
				expect(
					await runner.run('Reports.Helpers.LabelFor', [{ t: 'string', v: 'ok' }]),
				).toMatchObject({
					value: { t: 'string', v: 'Selected ok' },
				});
				await expect(runner.run('Standard.Helpers.LabelFor')).rejects.toThrow(/library/);
				expect(await runner.run('Entry.Shadow', [{ t: 'object', id: null }])).toMatchObject({
					status: 'runtime',
					error: { number: 91 },
				});
				expect(await runner.run('Entry.NoService')).toMatchObject({
					status: 'runtime',
					error: { number: 438 },
				});
			} finally {
				runner.dispose();
			}
		},
	);

	it('requires explicit dialect, local declared names, unique modules and bounded packages', async () => {
		const bytes = await fixture('text');
		const project = await readBasicVbaProject(bytes, 'text', [selected[1]!]);
		expect(project.projectName).toBe('Reports');
		expect(project.modules[0]!.source.indexOf('Public Function')).toBe(
			helper.indexOf('Public Function'),
		);
		await expect(
			readBasicVbaProject(await fixture('text', 'Sub M()\nEnd Sub'), 'text', selected),
		).rejects.toThrow(/VBASupport/);
		await expect(
			readBasicVbaProject(bytes, 'text', [...selected, { name: 'helpers' }]),
		).rejects.toThrow(/unique/);
		await expect(readBasicVbaProject(bytes, 'text', [{ name: 'Ignore' }])).rejects.toThrow();
		await expect(readBasicVbaProject(bytes, 'text', [{ name: 'Missing' }])).rejects.toThrow(
			/listed/,
		);
		await expect(
			readBasicVbaProject(bytes, 'text', selected, { maxInputBytes: 100 }),
		).rejects.toThrow();
		await expect(readBasicVbaProject(bytes, 'presentation', selected)).rejects.toThrow(
			/media type/,
		);
	});

	it('bounds a large sequence before sending any names to the Worker', async () => {
		const objects = new VbaHostObjects();
		const runner = new VbaRunner({ objects, start: channel });
		const project = await readBasicVbaProject(
			await fixture('spreadsheet'),
			'spreadsheet',
			selected,
		);
		try {
			const host = sheets(Array.from({ length: 4097 }, (_, i) => 'S' + i))(objects);
			expect((await runner.load({ ...host, ...project })).diagnostics).toEqual([]);
			expect(await runner.run('Entry.Report')).toMatchObject({
				status: 'runtime',
				error: { number: 7 },
			});
		} finally {
			runner.dispose();
		}
	});
});
