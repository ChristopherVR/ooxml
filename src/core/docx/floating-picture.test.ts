import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx, type Paragraph } from './index';
import { createFakeMeasurer, layoutDocumentModel } from './layout/index';
import { at } from './test-support/access';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const NS = `xmlns:w="${W}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;

const anchor = (wrap: string, position: string, extra = 'behindDoc="0"') =>
	`<w:r><w:drawing><wp:anchor ${extra}><wp:positionH relativeFrom="column">${position}</wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="952500" cy="952500"/>${wrap}<wp:docPr id="1" name="Picture"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;

async function fixture(body: string): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>',
	);
	zip.file('word/media/image1.png', new Uint8Array([137, 80, 78, 71]));
	return zip.generateAsync({ type: 'uint8array' });
}

describe('floating pictures', () => {
	it('parses wrapping and horizontal position from wp:anchor', async () => {
		const loaded = await loadDocx(
			await fixture(
				`<w:p>${anchor('<wp:wrapSquare wrapText="bothSides"/>', '<wp:align>right</wp:align>')}<w:r><w:t>Text</w:t></w:r></w:p>` +
					`<w:p>${anchor('<wp:wrapTopAndBottom/>', '<wp:posOffset>1905000</wp:posOffset>')}</w:p>` +
					`<w:p>${anchor('<wp:wrapNone/>', '<wp:align>left</wp:align>', 'behindDoc="1"')}</w:p>`,
			),
		);
		const images = loaded.model.blocks.map((block) => at((block as Paragraph).runs, 0).image);
		expect(images[0]).toMatchObject({
			anchored: true,
			placement: { wrap: 'square', align: 'right', relativeFrom: 'column' },
		});
		expect(images[1]?.placement).toMatchObject({ wrap: 'topAndBottom', offsetXPx: 200 });
		expect(images[2]?.placement).toMatchObject({ wrap: 'none', behindText: true });
		expect(images[0]?.placement).toMatchObject({ relativeFromV: 'paragraph', offsetYPx: 0 });
	});

	it('parses vertical alignment and offsets from wp:positionV', async () => {
		const xml = anchor('<wp:wrapNone/>', '<wp:posOffset>0</wp:posOffset>').replace(
			'<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>',
			'<wp:positionV relativeFrom="page"><wp:align>bottom</wp:align></wp:positionV>',
		);
		const loaded = await loadDocx(await fixture(`<w:p>${xml}</w:p>`));
		const image = at((at(loaded.model.blocks, 0) as Paragraph).runs, 0).image;
		expect(image?.placement).toMatchObject({ relativeFromV: 'page', alignV: 'bottom' });
		const offset = anchor('<wp:wrapNone/>', '<wp:posOffset>0</wp:posOffset>').replace(
			'<wp:posOffset>0</wp:posOffset></wp:positionV>',
			'<wp:posOffset>476250</wp:posOffset></wp:positionV>',
		);
		const shifted = await loadDocx(await fixture(`<w:p>${offset}</w:p>`));
		expect(at((at(shifted.model.blocks, 0) as Paragraph).runs, 0).image?.placement?.offsetYPx).toBe(
			50,
		);
	});

	it('places authored offsets in whole twips while saving the original precision', async () => {
		const picture = anchor('<wp:wrapNone/>', '<wp:posOffset>37672</wp:posOffset>').replace(
			'<wp:posOffset>0</wp:posOffset></wp:positionV>',
			'<wp:posOffset>-37672</wp:posOffset></wp:positionV>',
		);
		const loaded = await loadDocx(await fixture(`<w:p>${picture}<w:r><w:t>Text</w:t></w:r></w:p>`));
		const page = at(layoutDocumentModel(loaded.model, createFakeMeasurer()).pages, 0);
		const placed = at(page.floats ?? [], 0);
		expect(placed.xPx - placed.originXPx).toBeCloseTo(59 / 15, 10);
		expect(placed.yPx - placed.originYPx).toBeCloseTo(-59 / 15, 10);

		at((at(loaded.model.blocks, 0) as Paragraph).runs, 1).text = 'Edited text';
		const zip = await JSZip.loadAsync(await loaded.save(loaded.model));
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(xml).toContain('<wp:posOffset>37672</wp:posOffset>');
		expect(xml).toContain('<wp:posOffset>-37672</wp:posOffset>');
	});

	it('places a vertical offset from the effect bounds when horizontally aligned', async () => {
		const picture = anchor('<wp:wrapNone/>', '<wp:align>right</wp:align>').replace(
			'<wp:docPr',
			'<wp:effectExtent l="0" t="63500" r="0" b="0"/><wp:docPr',
		);
		const loaded = await loadDocx(await fixture(`<w:p>${picture}</w:p>`));
		const page = at(layoutDocumentModel(loaded.model, createFakeMeasurer()).pages, 0);
		const placed = at(page.floats ?? [], 0);
		expect(placed.yPx - placed.originYPx).toBeCloseTo(20 / 3, 8);
	});

	it('sizes the effect box as a percentage of the page and preserves the authored extents', async () => {
		const width =
			'<wp14:sizeRelH relativeFrom="page"><wp14:pctWidth>49999</wp14:pctWidth></wp14:sizeRelH>';
		const height =
			'<wp14:sizeRelV relativeFrom="page"><wp14:pctHeight>33333</wp14:pctHeight></wp14:sizeRelV>';
		const picture = anchor('<wp:wrapNone/>', '<wp:posOffset>0</wp:posOffset>')
			.replace(
				'<wp:anchor ',
				'<wp:anchor xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" ',
			)
			.replace('<wp:docPr', '<wp:effectExtent l="0" t="0" r="11430" b="18415"/><wp:docPr')
			.replace('</wp:anchor>', `${width}${height}</wp:anchor>`);
		const loaded = await loadDocx(await fixture(`<w:p>${picture}<w:r><w:t>Text</w:t></w:r></w:p>`));
		const page = at(layoutDocumentModel(loaded.model, createFakeMeasurer()).pages, 0);
		const placed = at(page.floats ?? [], 0);
		expect(placed.widthPx).toBeCloseTo(6090 / 15, 8);
		expect(placed.heightPx).toBeCloseTo(5246 / 15, 8);

		at((at(loaded.model.blocks, 0) as Paragraph).runs, 1).text = 'Edited text';
		const zip = await JSZip.loadAsync(await loaded.save(loaded.model));
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(xml).toContain('<wp:extent cx="952500" cy="952500"/>');
		expect(xml).toContain(`${width}${height}`);
	});

	it('keeps the anchor XML when text beside a floating picture is edited', async () => {
		const loaded = await loadDocx(
			await fixture(
				`<w:p>${anchor('<wp:wrapSquare wrapText="bothSides"/>', '<wp:align>right</wp:align>')}<w:r><w:t>Text</w:t></w:r></w:p>`,
			),
		);
		at((at(loaded.model.blocks, 0) as Paragraph).runs, 1).text = 'Edited text';
		const xml = await (
			await JSZip.loadAsync(await loaded.save(loaded.model))
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml).toContain('<wp:wrapSquare wrapText="bothSides"/>');
		expect(xml).toContain('<wp:align>right</wp:align>');
		expect(xml).toContain('Edited text');
	});
	it('writes a moved and resized floating picture and keeps wrapping and the media', async () => {
		const loaded = await loadDocx(
			await fixture(
				`<w:p>${anchor('<wp:wrapSquare wrapText="bothSides"/>', '<wp:align>right</wp:align>')}<w:r><w:t>Text</w:t></w:r></w:p>`,
			),
		);
		const image = at((at(loaded.model.blocks, 0) as Paragraph).runs, 0).image!;
		const { align: _align, ...rest } = image.placement!;
		image.placement = { ...rest, offsetXPx: 48, offsetYPx: 24 };
		image.widthPx = 120;
		image.heightPx = 60;
		const xml = await (
			await JSZip.loadAsync(await loaded.save(loaded.model))
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml).toContain('<wp:wrapSquare wrapText="bothSides"/>');
		expect(xml).toContain(
			'<wp:positionH relativeFrom="column"><wp:posOffset>457200</wp:posOffset>',
		);
		expect(xml).toContain(
			'<wp:positionV relativeFrom="paragraph"><wp:posOffset>228600</wp:posOffset>',
		);
		expect(xml).not.toContain('<wp:align>right</wp:align>');
		expect(xml).toContain('cx="1143000" cy="571500"');
		const again = await loadDocx(await loaded.save(loaded.model));
		const reread = at((at(again.model.blocks, 0) as Paragraph).runs, 0).image!;
		expect(reread).toMatchObject({
			widthPx: 120,
			heightPx: 60,
			placement: { wrap: 'square', offsetXPx: 48, offsetYPx: 24 },
		});
		expect(reread.placement?.align).toBeUndefined();
	});

	it('writes an alignment back when a picture is aligned again', async () => {
		const loaded = await loadDocx(
			await fixture(`<w:p>${anchor('<wp:wrapNone/>', '<wp:posOffset>95250</wp:posOffset>')}</w:p>`),
		);
		const image = at((at(loaded.model.blocks, 0) as Paragraph).runs, 0).image!;
		image.placement = { ...image.placement!, align: 'center' };
		const xml = await (
			await JSZip.loadAsync(await loaded.save(loaded.model))
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml).toContain('<wp:positionH relativeFrom="column"><wp:align>center</wp:align>');
	});
});
