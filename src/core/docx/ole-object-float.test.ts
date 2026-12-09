import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './index';
import { layoutDocumentModel } from './layout/layout';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
	),
	(c) => c.charCodeAt(0),
);
const measurer = { widthOf: (text: string) => text.length * 5, lineHeightOf: () => 20 };

async function fixture(style: string) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/></Types>',
	);
	zip.file('word/media/image1.png', PNG);
	zip.file('word/embeddings/oleObject1.bin', new Uint8Array([1, 2, 3]));
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="${R}/oleObject" Target="embeddings/oleObject1.bin"/><Relationship Id="rId3" Type="${R}/image" Target="media/image1.png"/></Relationships>`,
	);
	const object = `<w:object xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" w:dxaOrig="1812" w:dyaOrig="1746"><v:shape id="ole_rId2" style="${style}" o:ole=""><v:imagedata r:id="rId3" o:title=""/></v:shape><o:OLEObject Type="Embed" ProgID="" ShapeID="ole_rId2" DrawAspect="Content" ObjectID="_1" r:id="rId2"/></w:object>`;
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}" xmlns:r="${R}"><w:body><w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r>${object}<w:t>Header</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/><w:sectPr><w:pgSz w:w="12000" w:h="16000"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0"/></w:sectPr></w:body></w:document>`,
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

const rowHeight = (model: Awaited<ReturnType<typeof fixture>>['model']) => {
	const table = layoutDocumentModel(model, measurer).pages[0]!.columns[0]!.blocks[0]!;
	return table.kind === 'table' ? table.rows[0]!.heightPx : -1;
};

describe('embedded objects with an absolutely positioned VML shape', () => {
	it('float beside the text instead of setting the row height (3185)', async () => {
		const floating = await fixture(
			'position:absolute;margin-left:371.25pt;margin-top:10.85pt;width:64.55pt;height:58.2pt;mso-position-horizontal-relative:text;mso-position-vertical-relative:text',
		);
		const cell = floating.model.blocks[0]!;
		if (cell.type !== 'table') throw new Error('expected a table');
		const runs = cell.rows[0]![0]!.paragraphs[0]!;
		if (runs.type !== 'paragraph') throw new Error('expected a paragraph');
		expect(runs.runs.find((run) => run.image)?.image).toMatchObject({ anchored: true });
		expect(rowHeight(floating.model)).toBe(20);
		const inline = await fixture('width:64.55pt;height:58.2pt');
		expect(rowHeight(inline.model)).toBeGreaterThan(70);
	});
	it('keeps the object XML when saved unchanged', async () => {
		const loaded = await fixture(
			'position:absolute;margin-left:10pt;margin-top:5pt;width:64.55pt;height:58.2pt',
		);
		const before = await (
			await JSZip.loadAsync(await loaded.save(loaded.model))
		)
			.file('word/document.xml')!
			.async('string');
		expect(before).toContain('margin-left:10pt;margin-top:5pt;width:64.55pt;height:58.2pt');
		expect(before).toContain('<w:t>Header</w:t>');
	});
	it('moves a floating object by patching its VML style only', async () => {
		const loaded = await fixture(
			'position:absolute;margin-left:10pt;margin-top:5pt;width:64.55pt;height:58.2pt',
		);
		const table = loaded.model.blocks[0]!;
		if (table.type !== 'table') throw new Error('expected a table');
		const image = table.rows[0]![0]!.paragraphs[0]!.runs.find((run) => run.image)!.image!;
		image.placement = { ...image.placement!, offsetXPx: 40 };
		const saved = await (
			await JSZip.loadAsync(await loaded.save(loaded.model))
		)
			.file('word/document.xml')!
			.async('string');
		expect(saved).toContain('margin-left:30pt');
		expect(saved).toContain('o:OLEObject');
		expect(saved).toContain('<w:t>Header</w:t>');
	});
});
