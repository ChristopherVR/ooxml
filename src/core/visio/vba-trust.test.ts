// A Visio edit or template conversion never carries a VBA project the drawing does not trust, even
// in a macro-enabled package (here one of two related projects): it refuses until the project is
// removed, as Word and PowerPoint remove such a project on every save.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { SYNTHETIC_PROJECT } from '../opc/__fixtures__/vba-packages';
import { inspectVbaPackageBytes } from '../opc/vba';
import { editVsdx } from './edit';
import { convertVsdxToTemplate } from './save-template';
import { fixture, relation, relations, shape } from './test-fixtures';

const TYPES = 'http://schemas.openxmlformats.org/package/2006/content-types';
const DRAWING_MACRO = 'application/vnd.ms-visio.drawing.macroEnabled.main+xml';
const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const command = { type: 'replace-plain-text' as const, pageId: '0', shapeId: '1', text: 'New' };

/** A .vsdm whose document part relates two projects, the second under an unremarkable name. */
const twoProjects = () =>
	fixture({
		pages: [{ id: '0', contents: `<Shapes>${shape('1', '<Text>Old</Text>')}</Shapes>` }],
		edit(zip: JSZip) {
			zip.file(
				'[Content_Types].xml',
				`<Types xmlns="${TYPES}"><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Default Extension="dat" ContentType="application/octet-stream"/><Override PartName="/visio/document.xml" ContentType="${DRAWING_MACRO}"/></Types>`,
			);
			zip.file('visio/vbaProject.bin', SYNTHETIC_PROJECT);
			zip.file('visio/second.dat', SYNTHETIC_PROJECT);
			zip.file(
				'visio/_rels/document.xml.rels',
				relations(
					relation('rId1', 'pages', 'pages/pages.xml') +
						`<Relationship Id="rId9" Type="${VBA_REL}" Target="vbaProject.bin"/>` +
						`<Relationship Id="rId10" Type="${VBA_REL}" Target="second.dat"/>`,
				),
			);
		},
	});

describe('Visio untrusted VBA projects', () => {
	it('are refused by an edit until removed', async () => {
		const bytes = await twoProjects();
		expect(await inspectVbaPackageBytes(bytes)).toMatchObject({
			trusted: false,
			macroEnabled: true,
			suspicion: ['multiple-projects'],
		});
		await expect(editVsdx(bytes, [command])).rejects.toMatchObject({
			code: 'UNSUPPORTED_EDIT_PACKAGE',
		});
		const removed = await editVsdx(bytes, [command], { vbaProject: null });
		expect(await inspectVbaPackageBytes(removed.bytes)).toMatchObject({ hasMacros: false });
	});

	it('are refused by a template conversion', async () => {
		await expect(convertVsdxToTemplate(await twoProjects())).rejects.toMatchObject({
			code: 'UNSUPPORTED_EDIT_PACKAGE',
		});
	});

	it('make the document part the one main part when removed', async () => {
		// The root also names visio/doc2.xml, a macro-enabled part relating a project of its own.
		const bytes = await fixture({
			pages: [{ id: '0', contents: `<Shapes>${shape('1', '<Text>Old</Text>')}</Shapes>` }],
			edit(zip: JSZip) {
				zip.file(
					'[Content_Types].xml',
					`<Types xmlns="${TYPES}"><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Override PartName="/visio/document.xml" ContentType="application/vnd.ms-visio.drawing.main+xml"/><Override PartName="/visio/doc2.xml" ContentType="${DRAWING_MACRO}"/></Types>`,
				);
				zip.file('visio/doc2.xml', '<VisioDocument/>');
				zip.file('visio/proj2.bin', SYNTHETIC_PROJECT);
				zip.file(
					'visio/_rels/doc2.xml.rels',
					relations(`<Relationship Id="rId1" Type="${VBA_REL}" Target="proj2.bin"/>`),
				);
				zip.file(
					'_rels/.rels',
					relations(
						relation('rId1', 'document', 'visio/document.xml') +
							'<Relationship Id="rId92" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="visio/doc2.xml"/>',
					),
				);
			},
		});
		expect(await inspectVbaPackageBytes(bytes)).toMatchObject({ trusted: false });
		await expect(editVsdx(bytes, [command])).rejects.toMatchObject({
			code: 'UNSUPPORTED_EDIT_PACKAGE',
		});
		const removed = await editVsdx(bytes, [command], { vbaProject: null });
		const zip = await JSZip.loadAsync(removed.bytes);
		const root = await zip.file('_rels/.rels')!.async('string');
		expect(root).not.toContain('officeDocument');
		expect(root).toContain('Target="visio/document.xml"');
		expect(zip.file('visio/proj2.bin')).toBeNull();
		expect(await inspectVbaPackageBytes(removed.bytes)).toMatchObject({
			hasMacros: false,
			mainPart: 'visio/document.xml',
		});
	});
});
