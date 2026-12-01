import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx, resolveRunFormatting, resolveTableStyleFormatting } from './index';
import type { InlineImage, Paragraph } from './model';
import { computeListLabels } from './numbering-format';
import { prepareValue } from './form-fill-values';
import type { FormFieldInfo } from './form-fill-fields';

// Names read from a .docx (a field text format, an element name, a style
// id, a picture bullet id, a watermark colour) are looked up in tables and maps. A name that is
// only a member of Object.prototype must read like an unknown name.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const VML = 'urn:schemas-microsoft-com:vml';
const PNG = Uint8Array.from([137, 80, 78, 71, 13, 10, 26, 10, 1, 2, 3]);
const TYPES =
	'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>';

async function docx(files: Record<string, string | Uint8Array>): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file('[Content_Types].xml', TYPES);
	for (const [name, content] of Object.entries(files)) zip.file(name, content);
	return zip.generateAsync({ type: 'uint8array' });
}
const documentXml = (body: string) =>
	`<?xml version="1.0"?><w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}<w:sectPr/></w:body></w:document>`;
const rels = (items: string) =>
	`<?xml version="1.0"?><Relationships xmlns="${PKG}">${items}</Relationships>`;

const field = (format: string): FormFieldInfo =>
	({
		id: 'field:t',
		source: 'legacy',
		type: 'text',
		label: 't',
		labelParts: ['t'],
		value: '',
		format,
		fillable: true,
	}) as FormFieldInfo;

describe('docx legacy text field formats', () => {
	it('still applies a real Word text format', () => {
		expect(prepareValue(field('UPPERCASE'), 'hello world')).toEqual({ text: 'HELLO WORLD' });
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`fills a field whose format is ${name} like an unknown format`, () => {
			expect(prepareValue(field(name), 'hello world')).toEqual({ text: 'hello world' });
		});
	}
});

describe('docx element names in a paragraph', () => {
	for (const name of ['constructor', 'toString', 'hasOwnProperty', 'valueOf']) {
		it(`parses a paragraph holding <w:${name}/>`, async () => {
			const bytes = await docx({
				'word/document.xml': documentXml(`<w:p><w:${name}/><w:r><w:t>Kept</w:t></w:r></w:p>`),
			});
			const loaded = await loadDocx(bytes);
			const paragraph = loaded.model.blocks[0] as Paragraph;
			expect(paragraph.runs.map((run) => run.text).join('')).toBe('Kept');
		});
	}
});

describe('docx watermark colours', () => {
	const headerDocx = (fill: string) =>
		docx({
			'word/document.xml': `<?xml version="1.0"?><w:document xmlns:w="${W}" xmlns:r="${R}"><w:body><w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr></w:body></w:document>`,
			'word/_rels/document.xml.rels': rels(
				`<Relationship Id="rId1" Type="${R}/header" Target="header1.xml"/>`,
			),
			'word/header1.xml': `<w:hdr xmlns:w="${W}"><w:p><w:r><w:pict><v:shape xmlns:v="${VML}" id="PowerPlusWaterMarkObject1" type="#_x0000_t136" style="position:absolute;width:412pt;height:165pt" fillcolor="${fill}"><v:textpath style="font-family:&quot;Calibri&quot;" string="DRAFT"/></v:shape></w:pict></w:r></w:p></w:hdr>`,
		});
	const colorOf = async (fill: string) => {
		const loaded = await loadDocx(await headerDocx(fill));
		const paragraph = loaded.model.sections![0]!.headers!.default!.blocks[0] as Paragraph;
		const image = paragraph.runs.find((run) => run.image?.watermark)?.image as InlineImage;
		return image.watermark?.color;
	};

	it('still reads a named colour', async () => {
		expect(await colorOf('red')).toBe('#ff0000');
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`reads fillcolor ${name} like an unknown colour name`, async () => {
			expect(await colorOf(name)).toBe(await colorOf('notAColour'));
		});
	}
});

describe('docx style and picture bullet ids after a structuredClone', () => {
	const STYLES = `<?xml version="1.0"?><w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Normal"/></w:style><w:style w:type="character" w:styleId="Emph"><w:name w:val="Emph"/><w:rPr><w:b/></w:rPr></w:style><w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/><w:tblPr/><w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style></w:styles>`;
	const NUMBERING = (id: string) =>
		`<?xml version="1.0"?><w:numbering xmlns:w="${W}" xmlns:r="${R}" xmlns:v="${VML}" xmlns:o="urn:schemas-microsoft-com:office:office"><w:numPicBullet w:numPicBulletId="0"><w:pict><v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:9pt;height:12pt"><v:imagedata r:id="rId1" o:title="bullet"/></v:shape></w:pict></w:numPicBullet><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="-"/><w:lvlPicBulletId w:val="${id}"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
	const cloned = async (id: string) => {
		const bytes = await docx({
			'word/document.xml': documentXml(
				`<w:p><w:pPr><w:pStyle w:val="${id}"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:rPr><w:rStyle w:val="${id}"/></w:rPr><w:t>Item</w:t></w:r></w:p>`,
			),
			'word/_rels/document.xml.rels': rels(
				`<Relationship Id="rId1" Type="${R}/numbering" Target="numbering.xml"/><Relationship Id="rId2" Type="${R}/styles" Target="styles.xml"/>`,
			),
			'word/styles.xml': STYLES,
			'word/numbering.xml': NUMBERING(id),
			'word/_rels/numbering.xml.rels': rels(
				`<Relationship Id="rId1" Type="${R}/image" Target="media/image1.png"/>`,
			),
			'word/media/image1.png': PNG,
		});
		const loaded = await loadDocx(bytes);
		// revision-commands and form-fill-write hand the renderer a structuredClone of the model.
		return structuredClone(loaded.model);
	};

	it('still resolves a real picture bullet, table style and character style', async () => {
		const model = await cloned('0');
		const paragraph = model.blocks[0] as Paragraph;
		expect(computeListLabels(model).get(paragraph.id)?.picture?.partName).toBe(
			'word/media/image1.png',
		);
		expect(
			resolveRunFormatting({ text: 'x', style: 'Emph' }, { runCatalog: model.characterStyles }),
		).toMatchObject({ bold: true });
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`draws no picture for the picture bullet id ${name}`, async () => {
			const model = await cloned(name);
			const paragraph = model.blocks[0] as Paragraph;
			expect(computeListLabels(model).get(paragraph.id)?.picture).toBeUndefined();
		});

		it(`reads the table style id ${name} like an unknown id`, async () => {
			const model = await cloned(name);
			const look = { firstRow: true };
			expect(resolveTableStyleFormatting(name, model.tableStyles, look, 0, 2, 0, 2)).toEqual(
				resolveTableStyleFormatting('notAStyle', model.tableStyles, look, 0, 2, 0, 2),
			);
		});

		it(`reads the paragraph style id ${name} like an unknown id`, async () => {
			const model = await cloned(name);
			const context = (id: string) => ({
				paragraphStyleId: id,
				paragraphCatalog: model.paragraphStyles,
				runCatalog: model.characterStyles,
			});
			expect(resolveRunFormatting({ text: 'x' }, context(name))).toEqual(
				resolveRunFormatting({ text: 'x' }, context('notAStyle')),
			);
		});

		it(`reads the character style id ${name} like an unknown id`, async () => {
			const model = await cloned(name);
			const context = { runCatalog: model.characterStyles };
			expect(resolveRunFormatting({ text: 'x', style: name }, context)).toEqual(
				resolveRunFormatting({ text: 'x', style: 'notAStyle' }, context),
			);
		});
	}
});
