import JSZip from 'jszip';
import { expect, it } from 'vitest';
import type { Paragraph } from './model';
import { loadDocx } from './parse';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006';
const object = (inner: string) =>
	`<w:object w:dxaOrig="1440" w:dyaOrig="720"><v:shape id="s" style="width:72pt;height:36pt"/>${inner}</w:object>`;
const control = (id: string) => object(`<w:control r:id="${id}" w:name="X" w:shapeid="s"/>`);
const ocx = (classId: string, properties: Record<string, string>) =>
	`<ax:ocx ax:classid="{${classId}}" ax:persistence="persistPropertyBag" xmlns:ax="http://schemas.microsoft.com/office/2006/activeX">${Object.entries(
		properties,
	)
		.map(([name, value]) => `<ax:ocxPr ax:name="${name}" ax:value="${value}"/>`)
		.join('')}</ax:ocx>`;

async function labels(objects: string[], parts: [type: string, name: string, content: string][]) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
	);
	const rels = (content: string) =>
		`<Relationships xmlns="${PKG}/relationships">${content}</Relationships>`;
	zip.file(
		'_rels/.rels',
		rels(`<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>`),
	);
	zip.file(
		'word/_rels/document.xml.rels',
		rels(
			parts
				.map(
					([type, name], index) =>
						`<Relationship Id="o${index + 1}" Type="${R}/${type}" Target="${name}"/>`,
				)
				.join(''),
		),
	);
	for (const [, name, content] of parts) zip.file(`word/${name}`, content);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${R}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><w:body>${objects
			.map((item) => `<w:p><w:r>${item}</w:r></w:p>`)
			.join('')}<w:sectPr/></w:body></w:document>`,
	);
	const bytes = await zip.generateAsync({ type: 'uint8array' });
	const { model, save } = await loadDocx(bytes);
	expect(await save(model)).toEqual(bytes);
	return model.blocks.map((block) => (block as Paragraph).runs[0]!.image?.unsupported);
}

it('names a control without a picture by its kind and caption', async () => {
	const button = 'D7053240-CE69-11CD-A777-00DD01143C57';
	const box = '8BD21D10-EC42-11CE-9E0D-00AA006002F3';
	expect(
		await labels(['o1', 'o2', 'o3', 'o4'].map(control), [
			['control', 'activeX/activeX1.xml', ocx(button, { Caption: 'Send  now' })],
			['control', 'activeX/activeX2.xml', ocx(box, { Value: 'x', PasswordChar: '42', Text: 'pw' })],
			['control', 'activeX/activeX3.xml', ocx('00000000-0000-0000-0000-000000000000', {})],
			['control', 'activeX/activeX4.xml', '<broken'],
		]),
	).toEqual(['Command button: Send now', 'Text box', 'ActiveX control', 'ActiveX control']);
});

it('names an embedded file without a picture by its kind', async () => {
	const ole = (id: string) =>
		object(`<o:OLEObject Type="Embed" ProgID="P" ShapeID="s" r:id="${id}"/>`);
	expect(
		await labels(
			[ole('o1'), ole('o2')],
			[
				['package', 'embeddings/a.xlsx', 'x'],
				['oleObject', 'embeddings/oleObject1.bin', 'x'],
			],
		),
	).toEqual(['Embedded Excel workbook', 'Embedded object']);
});
