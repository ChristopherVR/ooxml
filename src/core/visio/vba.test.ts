// The VBA project of Visio packages: described on parse, kept byte for byte and never run, and
// replaced, added or removed by the `vbaProject` edit option through the shared opc/vba transform.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { OTHER_PROJECT, SYNTHETIC_PROJECT } from '../opc/__fixtures__/vba-packages';
import { officePackageExtension } from '../opc/vba';
import { editVsdx } from './edit';
import { parseVsdx } from './parser';
import { fixture, relation, relations, shape } from './test-fixtures';
import { readVisioVbaProject } from './vba';

const TYPES = 'http://schemas.openxmlformats.org/package/2006/content-types';
const DRAWING = 'application/vnd.ms-visio.drawing.main+xml';
const DRAWING_MACRO = 'application/vnd.ms-visio.drawing.macroEnabled.main+xml';
const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const SIG_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature';
const command = { type: 'replace-plain-text' as const, pageId: '0', shapeId: '1', text: 'New' };

/** A one-page drawing of `mainType`, with a related project (and signature) when asked. */
function drawing(mainType: string, options: { project?: boolean; signed?: boolean } = {}) {
	return fixture({
		pages: [{ id: '0', contents: `<Shapes>${shape('1', '<Text>Old</Text>')}</Shapes>` }],
		edit(zip) {
			const overrides = options.signed
				? '<Override PartName="/visio/vbaProjectSignature.bin" ContentType="application/vnd.ms-office.vbaProjectSignature"/>'
				: '';
			const macro = options.project
				? '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
				: '';
			zip.file(
				'[Content_Types].xml',
				`<Types xmlns="${TYPES}">${macro}<Override PartName="/visio/document.xml" ContentType="${mainType}"/>${overrides}</Types>`,
			);
			if (!options.project) return;
			zip.file('visio/vbaProject.bin', SYNTHETIC_PROJECT);
			zip.file(
				'visio/_rels/document.xml.rels',
				relations(
					relation('rId1', 'pages', 'pages/pages.xml') +
						`<Relationship Id="rId9" Type="${VBA_REL}" Target="vbaProject.bin"/>`,
				),
			);
			if (options.signed) {
				zip.file('visio/vbaProjectSignature.bin', Uint8Array.of(0x30, 0x82));
				zip.file(
					'visio/_rels/vbaProject.bin.rels',
					relations(`<Relationship Id="rId1" Type="${SIG_REL}" Target="vbaProjectSignature.bin"/>`),
				);
			}
		},
	});
}

const codes = (result: { diagnostics: readonly { code: string }[] }) =>
	result.diagnostics.map((item) => item.code);

describe('Visio VBA projects', () => {
	it('describes a project on parse and reads its bytes', async () => {
		const bytes = await drawing(DRAWING_MACRO, { project: true, signed: true });
		const document = await parseVsdx(bytes);
		expect(document.vba).toMatchObject({
			hasProject: true,
			partName: 'visio/vbaProject.bin',
			macroEnabled: true,
			signed: true,
			suspicious: false,
		});
		expect(codes(document)).toContain('macros-not-run');
		expect(await readVisioVbaProject(bytes)).toEqual(SYNTHETIC_PROJECT);
	});

	it('keeps a project byte for byte through an edit', async () => {
		const result = await editVsdx(await drawing(DRAWING_MACRO, { project: true }), [command]);
		const zip = await JSZip.loadAsync(result.bytes);
		expect(await zip.file('visio/vbaProject.bin')!.async('uint8array')).toEqual(SYNTHETIC_PROJECT);
	});

	it('adds a project with an edit, saving a .vsdm Visio recognises', async () => {
		const result = await editVsdx(await drawing(DRAWING), [command], {
			vbaProject: SYNTHETIC_PROJECT,
		});
		expect(codes(result)).toEqual(
			expect.arrayContaining(['VBA_PROJECT_ADDED', 'VBA_MADE_MACRO_ENABLED']),
		);
		expect(await officePackageExtension(result.bytes)).toBe('vsdm');
		const zip = await JSZip.loadAsync(result.bytes);
		expect(await zip.file('[Content_Types].xml')!.async('string')).toContain(
			`<Override PartName="/visio/document.xml" ContentType="${DRAWING_MACRO}"/>`,
		);
		expect(await zip.file('visio/_rels/document.xml.rels')!.async('string')).toContain(VBA_REL);
		const document = await parseVsdx(result.bytes);
		expect(document.vba).toMatchObject({ hasProject: true, suspicious: false });
		expect(document.pages[0]!.shapes[0]!.text.plainText).toContain('New');
	});

	it('adds a project to a drawing saved as a template', async () => {
		const result = await editVsdx(await drawing(DRAWING), [], {
			saveAsTemplate: true,
			vbaProject: SYNTHETIC_PROJECT,
		});
		expect(await officePackageExtension(result.bytes)).toBe('vstm');
	});

	it('replaces a project and drops its signature', async () => {
		const result = await editVsdx(
			await drawing(DRAWING_MACRO, { project: true, signed: true }),
			[],
			{
				vbaProject: OTHER_PROJECT,
			},
		);
		expect(codes(result)).toEqual(
			expect.arrayContaining(['VBA_SIGNATURES_REMOVED', 'VBA_PROJECT_REPLACED']),
		);
		const zip = await JSZip.loadAsync(result.bytes);
		expect(await zip.file('visio/vbaProject.bin')!.async('uint8array')).toEqual(OTHER_PROJECT);
		expect(zip.file('visio/vbaProjectSignature.bin')).toBeNull();
		expect((await parseVsdx(result.bytes)).vba?.signed).toBe(false);
	});

	it('removes a project, saving a .vsdx', async () => {
		const result = await editVsdx(await drawing(DRAWING_MACRO, { project: true }), [], {
			vbaProject: null,
		});
		expect(await officePackageExtension(result.bytes)).toBe('vsdx');
		const zip = await JSZip.loadAsync(result.bytes);
		expect(zip.file('visio/vbaProject.bin')).toBeNull();
		expect((await parseVsdx(result.bytes)).vba).toBeUndefined();
	});

	it('reports a project the content type does not declare and refuses to edit it', async () => {
		const bytes = await drawing(DRAWING, { project: true });
		const document = await parseVsdx(bytes);
		expect(document.vba).toMatchObject({ hasProject: true, suspicious: true });
		expect(codes(document)).toContain('macros-untrusted');
		await expect(editVsdx(bytes, [command])).rejects.toMatchObject({
			code: 'UNSUPPORTED_EDIT_PACKAGE',
		});
	});

	it('removes an undeclared project with vbaProject null, then edits the drawing', async () => {
		const bytes = await drawing(DRAWING, { project: true });
		const result = await editVsdx(bytes, [command], { vbaProject: null });
		expect(codes(result)).toContain('VBA_PROJECT_REMOVED');
		expect((await JSZip.loadAsync(result.bytes)).file('visio/vbaProject.bin')).toBeNull();
		expect((await parseVsdx(result.bytes)).vba).toBeUndefined();
	});

	it('describes a related project whatever its part is called', async () => {
		const bytes = await fixture({
			pages: [{ id: '0', contents: `<Shapes>${shape('1', '<Text>Old</Text>')}</Shapes>` }],
			edit(zip) {
				zip.file('visio/macros.dat', SYNTHETIC_PROJECT);
				zip.file(
					'visio/_rels/document.xml.rels',
					relations(
						relation('rId1', 'pages', 'pages/pages.xml') +
							`<Relationship Id="rId9" Type="${VBA_REL}" Target="macros.dat"/>`,
					),
				);
			},
		});
		const document = await parseVsdx(bytes);
		expect(document.vba).toMatchObject({ hasProject: true, suspicious: true, trusted: false });
		expect(codes(document)).toContain('macros-untrusted');
	});
});
