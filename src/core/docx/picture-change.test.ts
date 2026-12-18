import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx, replacePictureImage, type InlineImage, type Paragraph } from './index';
import { at } from './test-support/access';

const NS = [
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
	'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
	'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
].join(' ');
const drawing = (id: number, rel: string, alt: string, cx = 1219200, cy = 1219200, rect = '') =>
	`<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="Picture ${id}" descr="${alt}"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name=""/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rel}"/>${rect}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const rel = (id: string, target: string) =>
	`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${target}"/>`;
const PNG = new Uint8Array([137, 80, 78, 71]);
const NEW = new Uint8Array([137, 80, 78, 71, 1, 2, 3]);
const next = (extra: Partial<Parameters<typeof replacePictureImage>[1]> = {}) => ({
	partName: 'word/media/changed-1.png',
	contentType: 'image/png',
	widthPx: 128,
	heightPx: 128,
	...extra,
});

async function load(body: string, rels: string) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/></Types>',
	);
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body><w:p>${body}</w:p><w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`,
	);
	zip.file('word/media/image1.png', PNG);
	zip.file('word/media/image2.png', PNG);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}
const images = (loaded: Awaited<ReturnType<typeof loadDocx>>) =>
	(at(loaded.model.blocks, 0) as Paragraph).runs.map((run) => run.image!);
async function entries(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	return {
		names: Object.keys(zip.files),
		xml: await zip.file('word/document.xml')!.async('string'),
		rels: await zip.file('word/_rels/document.xml.rels')!.async('string'),
	};
}
const pending = new Map([['word/media/changed-1.png', { bytes: NEW, contentType: 'image/png' }]]);

describe('replacePictureImage (Word Change Picture)', () => {
	const base: InlineImage = {
		relId: 'rId1',
		partName: 'word/media/image1.png',
		contentType: 'image/png',
		widthPx: 128,
		heightPx: 64,
		altText: 'Logo',
		pictureFill: { kind: 'picture', crop: { cropLeft: 0.25 } },
	};
	it('keeps size, crop and alt text for an image of the same proportions', () => {
		const out = replacePictureImage(base, next({ widthPx: 400, heightPx: 150 }));
		expect(out).toMatchObject({ widthPx: 128, heightPx: 64, altText: 'Logo', relId: 'rId1' });
		expect(out.pictureFill?.crop).toEqual({ cropLeft: 0.25 });
	});
	it('fits a differently shaped image into the old frame and clears the crop', () => {
		const out = replacePictureImage(base, next({ widthPx: 100, heightPx: 400 }));
		expect(out.heightPx).toBe(64);
		expect(out.widthPx).toBeCloseTo(16);
		expect(out.pictureFill?.crop).toBeUndefined();
	});
	it('keeps the frame when the new image could not be measured', () => {
		const out = replacePictureImage(base, next({ widthPx: 0, heightPx: 0 }));
		expect(out).toMatchObject({ widthPx: 128, heightPx: 64 });
	});
	it('refuses legacy VML pictures and non-pictures', () => {
		expect(() => replacePictureImage({ ...base, vmlFloat: true }, next())).toThrow();
		const { pictureFill: _fill, ...bare } = base;
		expect(() => replacePictureImage(bare, next())).toThrow();
	});
});

describe('Change Picture round trip', () => {
	const shared = drawing(1, 'rId1', 'First') + drawing(2, 'rId1', 'Second');
	const rels = rel('rId1', 'media/image1.png') + rel('rId2', 'media/image2.png');

	it('changes one of two pictures sharing a part without touching the other', async () => {
		const loaded = await load(shared, rels);
		const [first] = images(loaded);
		(at(loaded.model.blocks, 0) as Paragraph).runs[0]!.image = replacePictureImage(first!, next());
		const out = await entries(await loaded.save(loaded.model, pending));
		expect(out.names).toContain('word/media/changed-1.png');
		// The second picture still shows image1.png, which stays with its relationship.
		expect(out.names).toContain('word/media/image1.png');
		expect(out.rels).toContain('media/image1.png');
		expect(out.rels).toContain('changed-1.png');
		expect(out.xml).toContain('descr="First"');
		expect(out.xml).toContain('<a:srgbClr val="FF0000"/>');
		const reloaded = images(
			await loadDocx(
				await (
					await JSZip.loadAsync(await loaded.save(loaded.model, pending))
				).generateAsync({ type: 'uint8array' }),
			),
		);
		expect(reloaded.map((image) => image.partName)).toEqual([
			'word/media/changed-1.png',
			'word/media/image1.png',
		]);
		expect(reloaded.map((image) => image.altText)).toEqual(['First', 'Second']);
	});

	it('removes the old part and relationship once no picture uses it', async () => {
		const loaded = await load(drawing(1, 'rId1', 'Only'), rels);
		const [only] = images(loaded);
		(at(loaded.model.blocks, 0) as Paragraph).runs[0]!.image = replacePictureImage(only!, next());
		const out = await entries(await loaded.save(loaded.model, pending));
		expect(out.names).not.toContain('word/media/image1.png');
		expect(out.rels).not.toContain('image1.png');
		// The unrelated picture part is not touched.
		expect(out.names).toContain('word/media/image2.png');
		expect(out.rels).toContain('image2.png');
	});

	it('does not treat a linked (external) picture as a picture it can change', async () => {
		const linked = drawing(1, 'rId9', 'Linked').replace('r:embed="rId9"', 'r:link="rId9"');
		const loaded = await load(
			linked,
			rels +
				'<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="file:///x.png" TargetMode="External"/>',
		);
		const [image] = images(loaded);
		expect(image?.partName ? 'picture' : 'none').toBe('none');
	});

	it('changes a picture in a header, keeping the body picture that shares its media', async () => {
		const zip = new JSZip();
		zip.file(
			'[Content_Types].xml',
			'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>',
		);
		zip.file(
			'word/document.xml',
			`<w:document ${NS}><w:body><w:p>${drawing(1, 'rId1', 'Body')}</w:p><w:sectPr><w:headerReference w:type="default" r:id="rId7"/></w:sectPr></w:body></w:document>`,
		);
		zip.file(
			'word/_rels/document.xml.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rId1', 'media/image1.png')}<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>`,
		);
		zip.file('word/header1.xml', `<w:hdr ${NS}><w:p>${drawing(2, 'rId1', 'Head')}</w:p></w:hdr>`);
		zip.file(
			'word/_rels/header1.xml.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rId1', 'media/image1.png')}</Relationships>`,
		);
		zip.file('word/media/image1.png', PNG);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const header = loaded.model.sections![0]!.headers!.default!;
		const run = (header.blocks[0] as Paragraph).runs[0]!;
		run.image = replacePictureImage(run.image!, next());
		const saved = await JSZip.loadAsync(await loaded.save(loaded.model, pending));
		const headerRels = await saved.file('word/_rels/header1.xml.rels')!.async('string');
		expect(headerRels).toContain('changed-1.png');
		expect(headerRels).not.toContain('image1.png');
		expect(await saved.file('word/header1.xml')!.async('string')).toContain('descr="Head"');
		// The body picture keeps its relationship and the part it names.
		expect(saved.file('word/media/image1.png')).not.toBeNull();
		expect(await saved.file('word/_rels/document.xml.rels')!.async('string')).toContain(
			'media/image1.png',
		);
		expect(saved.file('word/media/changed-1.png')).not.toBeNull();
	});
});
