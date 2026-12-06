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
});
