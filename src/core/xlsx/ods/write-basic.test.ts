import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { DEFAULT_VBA_MODEL_LIMITS } from '../../vba/limits';
import { basicVbaModule, calcVbaHost, VbaHostObjects, VbaRunner } from '../../vba/run';
import { channel } from '../../vba/run/test-channel';
import { getValue, putCell } from '../cells';
import { createWorkbook } from '../workbook';
import { loadOds, readOdsBasicModule, saveFlatOds, saveOds } from './index';
import { NS } from './odf';

const CATALOG = 'Basic/script-lc.xml';
const LIST = 'Basic/Standard/script-lb.xml';
const MODULE = 'Basic/Standard/Notes.xml';
const MANIFEST = 'META-INF/manifest.xml';
const LIBRARY = 'http://openoffice.org/2000/library';
const XML = '<?xml version="1.0" encoding="UTF-8"?>\n';
const COMMENT = "' <review> R&D ☃\r\n";
const selected = [{ name: 'Notes' }, { library: 'Local', name: 'Other' }];
const pack = (zip: JSZip) => zip.generateAsync({ type: 'uint8array' });

async function rewrite(zip: JSZip, path: string, from: string, to: string) {
	const original = await zip.file(path)!.async('string');
	expect(original).toContain(from);
	zip.file(path, original.replace(from, to));
}

// Match the local catalog, library and module records saved by LibreOffice Calc.
async function sample(standard = ['Notes', 'Omit'], source = "' &lt;review&gt; R&amp;D ☃&#13;\n") {
	const zip = await JSZip.loadAsync(await saveOds(createWorkbook()));
	const libraries = new Map([
		['Standard', standard],
		['Local', ['Other']],
	]);
	const marker = (element: string, file: string) =>
		`<!DOCTYPE ${element} PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "${file}.dtd">\n`;
	const ns = `xmlns:library="${LIBRARY}" xmlns:xlink="${NS.xlink}"`;
	const refs: string[] = [];
	const part = (path: string, body: string) => {
		zip.file(path, XML + body);
		refs.push(`<manifest:file-entry manifest:full-path="${path}" manifest:media-type="text/xml"/>`);
	};
	const catalog: string[] = [];
	for (const [library, names] of libraries) {
		catalog.push(`<library:library library:name="${library}" library:link="false"/>`);
		const dir = 'Basic/' + library + '/';
		const entries = names.map((name) => `<library:element library:name="${name}"/>`);
		part(
			dir + 'script-lb.xml',
			marker('library:library', 'library') +
				`<library:library ${ns} library:name="${library}" library:readonly="false" library:passwordprotected="false">${entries.join('')}</library:library>`,
		);
		for (const name of names) {
			part(
				dir + name + '.xml',
				marker('script:module', 'module') +
					`<script:module xmlns:script="http://openoffice.org/2000/script" script:name="${name}" script:language="StarBasic">${library === 'Standard' ? source : "' Other"}</script:module>`,
			);
		}
	}
	part(
		CATALOG,
		marker('library:libraries', 'libraries') +
			`<library:libraries ${ns}>${catalog.join('')}</library:libraries>`,
	);
	await rewrite(zip, MANIFEST, '</manifest:manifest>', refs.join('') + '</manifest:manifest>');
	zip.file('Dialogs/Standard/Example.xml', 'unselected dialog');
	zip.file('Scripts/python/example.py', 'unselected script');
	await rewrite(
		zip,
		'content.xml',
		'<office:body>',
		'<office:scripts><office:event-listeners/></office:scripts><office:body>',
	);
	return zip;
}

describe('ODS preservation of explicitly selected Basic source', () => {
	it('runs a selected module after save and reopen, only on an explicit request', async () => {
		const source = await pack(
			await sample(
				['Totals'],
				`Option VBASupport 1
Sub Report()
Dim s As Object
Set s = ThisComponent.Sheets.getByIndex(0)
s.getCellByPosition(1, 0).Value = s.getCellByPosition(0, 0).Value * 2
End Sub`,
			),
		);
		const original = await loadOds(source);
		putCell(original.sheets[0]!, 0, 0, { value: 21 });
		const saved = await saveOds(original, {
			basicModules: { source, modules: [{ name: 'Totals' }] },
		});
		const sheet = (await loadOds(saved)).sheets[0]!;
		const module = basicVbaModule('Totals', await readOdsBasicModule(saved, 'Totals'));
		const objects = new VbaHostObjects();
		const host = calcVbaHost({
			name: () => 'Report.ods',
			activeSheet: () => 0,
			readOnly: () => false,
			sheets: () => [
				{
					name: sheet.name,
					read: (row, col) => getValue(sheet, row, col) ?? null,
					write: ({ start }, data) => putCell(sheet, start.row, start.col, { value: data[0]![0]! }),
				},
			],
		})(objects);
		const runner = new VbaRunner({ objects, start: channel });
		try {
			expect((await runner.load({ ...host, modules: [module] })).diagnostics).toEqual([]);
			expect(sheet.rows.get(0)?.get(1)).toBeUndefined();
			expect(await runner.run('Totals.Report')).toMatchObject({ ok: true });
			expect(getValue(sheet, 0, 1)).toBe(42);
		} finally {
			runner.dispose();
		}
	});
	it('omits all scripts by default and warns on save and reopen', async () => {
		const source = await pack(await sample());
		const book = await loadOds(source);
		expect(book.requiresMacroCopy).toBe(true);
		const warnings: string[] = [];
		const saved = await saveOds(book, { onLoss: (messages) => warnings.push(...messages) });
		expect(warnings).toContain(
			'Basic modules, other scripts, event bindings and dialogs are omitted from .ods.',
		);
		expect((await loadOds(saved)).requiresMacroCopy).not.toBe(true);
		await expect(readOdsBasicModule(saved, 'Notes')).rejects.toThrow();
	});

	it('round-trips edits and only the selected plaintext modules through rebuilt libraries', async () => {
		const source = await pack(await sample());
		const book = await loadOds(source);
		putCell(book.sheets[0]!, 0, 0, { value: 42 });
		const warnings: string[] = [];
		const basicModules = { source, modules: selected };
		const saved = await saveOds(book, {
			basicModules,
			onLoss: (messages) => warnings.push(...messages),
		});
		expect(warnings.join(' ')).toContain('Only the selected Basic modules');
		expect(saved).toEqual(await saveOds(book, { basicModules }));
		const reopened = await loadOds(saved);
		expect(reopened.requiresMacroCopy).toBe(true);
		expect(getValue(reopened.sheets[0]!, 0, 0)).toBe(42);
		expect(await readOdsBasicModule(saved, 'Notes')).toBe(COMMENT);
		expect(await readOdsBasicModule(saved, 'Other', 'Local')).toBe("' Other");
		const zip = await JSZip.loadAsync(saved);
		const files = Object.keys(zip.files).filter((name) => /^(Basic|Scripts|Dialogs)\//.test(name));
		expect(files.sort()).toEqual(
			[CATALOG, LIST, MODULE, 'Basic/Local/script-lb.xml', 'Basic/Local/Other.xml'].sort(),
		);
		const manifest = await zip.file(MANIFEST)!.async('string');
		for (const file of files) {
			expect(manifest).toContain(`manifest:full-path="${file}"`);
			expect(await zip.file(file)!.async('string')).not.toMatch(/DOCTYPE|xlink:href|Omit/);
		}
		expect(await zip.file('content.xml')!.async('string')).not.toMatch(
			/office:scripts|event-listeners/,
		);
		const again = await saveOds(reopened, {
			basicModules: { source: saved, modules: [{ name: 'Notes' }] },
		});
		expect(await readOdsBasicModule(again, 'Notes')).toBe(COMMENT);
		await expect(readOdsBasicModule(again, 'Other', 'Local')).rejects.toThrow();
	});

	it('refuses flat output, missing, invalid, duplicate or excessive selections', async () => {
		const source = await pack(await sample());
		const book = await loadOds(source);
		await expect(
			saveFlatOds(book, { basicModules: { source, modules: selected } }),
		).rejects.toThrow(/flat/i);
		for (const modules of [
			[],
			[{ name: '../Notes' }],
			[{ name: 'Notes', library: '../Standard' }],
			[{ name: 'Missing' }],
			[{ name: 'Notes' }, { name: 'notes' }],
			Array.from({ length: DEFAULT_VBA_MODEL_LIMITS.maxModules + 1 }, (_, i) => ({
				name: 'Test' + i,
			})),
		]) {
			await expect(saveOds(book, { basicModules: { source, modules } })).rejects.toThrow();
		}
	});

	it.each([
		[CATALOG, 'library:link="false"', 'library:link="true"'],
		[CATALOG, 'library:link="false"', 'library:link="false" xlink:href="file:///elsewhere"'],
		[LIST, 'library:passwordprotected="false"', 'library:passwordprotected="true"'],
		[LIST, 'library:readonly="false"', 'library:readonly="true"'],
		[LIST, 'library.dtd', 'other.dtd'],
		[LIST, 'library:name="Notes"', 'library:name="Unlisted"'],
		[MODULE, 'script:name="Notes"', 'script:name="Mismatch"'],
		[MODULE, 'script:name="Notes"', 'script:name="Notes" script:moduleType="document"'],
		[MODULE, '</script:module>', '<script:event/></script:module>'],
		[MANIFEST, MODULE, 'Basic/Standard/Different.xml'],
		[MANIFEST, '</manifest:manifest>', '<manifest:encrypted-key/></manifest:manifest>'],
	])('rejects protected, linked or inconsistent %s with %s changed', async (path, from, to) => {
		const zip = await sample();
		await rewrite(zip, path, from, to);
		const source = await pack(zip);
		await expect(
			saveOds(await loadOds(source), { basicModules: { source, modules: selected } }),
		).rejects.toThrow();
	});

	it('refuses signature parts and malformed text bytes', async () => {
		for (const path of [
			'META-INF/macrosignatures.xml',
			'META-INF/documentsignatures.xml',
			MODULE,
		]) {
			const zip = await sample();
			zip.file(path, Uint8Array.of(0xff));
			const source = await pack(zip);
			await expect(
				saveOds(await loadOds(source), { basicModules: { source, modules: selected } }),
			).rejects.toThrow();
		}
	});

	it('bounds source across multiple individually valid modules', async () => {
		const { maxTotalChars, maxModuleChars } = DEFAULT_VBA_MODEL_LIMITS;
		const names = Array.from(
			{ length: Math.floor(maxTotalChars / maxModuleChars) + 1 },
			(_, i) => 'Text' + i,
		);
		const source = await pack(await sample(names, "'".padEnd(maxModuleChars, 'x')));
		await expect(
			saveOds(await loadOds(source), {
				basicModules: { source, modules: names.map((name) => ({ name })) },
			}),
		).rejects.toThrow(/oversized Basic source/);
	});
});
