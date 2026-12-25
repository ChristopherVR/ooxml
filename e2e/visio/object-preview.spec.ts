import { expect, test } from '@playwright/test';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { WMF } from '../../src/core/email/test-support/metafiles';
import { fixture, relations, shape } from '../../src/core/visio/test-fixtures';
import { openDemo } from './demo-page';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** An embedded object of an unknown program whose saved picture is a Windows metafile. */
const drawing = () =>
	fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', '<Cell N="PinX" V="4"/><Cell N="PinY" V="6"/><Cell N="Width" V="4"/><Cell N="Height" V="2"/><ForeignData ForeignType="Object" ObjectType="33280" ObjectWidth="4" ObjectHeight="2"><Rel r:id="rId9"/></ForeignData>', 'Type="Foreign"')}</Shapes>`,
			},
		],
		edit: (zip) => {
			zip.file(
				'[Content_Types].xml',
				'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="wmf" ContentType="image/x-wmf"/><Override PartName="/visio/document.xml" ContentType="application/vnd.ms-visio.drawing.main+xml"/><Override PartName="/visio/embeddings/oleObject1.bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/></Types>',
			);
			zip.file(
				'visio/pages/_rels/page1.xml.rels',
				relations(
					`<Relationship Id="rId9" Type="${R}/oleObject" Target="../embeddings/oleObject1.bin"/>`,
				),
			);
			zip.file('visio/embeddings/oleObject1.bin', new Uint8Array([1, 2, 3, 4]));
			zip.file(
				'visio/embeddings/_rels/oleObject1.bin.rels',
				relations(`<Relationship Id="rId1" Type="${R}/image" Target="../media/image1.wmf"/>`),
			);
			zip.file('visio/media/image1.wmf', WMF);
		},
	});

test('the metafile preview of an embedded object is drawn in the browser', async ({ page }) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await openDemo(page);
	await page.locator('#file').setInputFiles({
		name: 'object.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: Buffer.from(await drawing()),
	});
	await expect(page.locator('#file-name')).toHaveText('object.vsdx');
	const viewer = page.locator('visio-viewer');
	const image = viewer.locator('svg.paper [data-shape-id="1"] image');
	await expect(image).toHaveCount(1);
	const state = await viewer.evaluate((node) => {
		const { document } = (node as VisioViewerElement).controller.state;
		return {
			codes: document!.diagnostics.map(({ code }) => code),
			type: document!.pages[0]!.shapes[0]!.image?.mimeType,
		};
	});
	expect(state.type).toBe('image/svg+xml');
	expect(state.codes).toContain('emf-picture-rendering');
	expect(state.codes).not.toContain('ole-object-preview-pixels');
	expect(state.codes).not.toContain('ole-object-wmf-preview');
	expect(errors).toEqual([]);
});
