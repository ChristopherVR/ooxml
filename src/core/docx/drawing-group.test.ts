// A Word drawing group (`wpg:wgp`: a picture and a shape with text, as a cover or header template
// holds them) is read into the group shape, laid out as a float (anchored) or in the line (inline),
// and keeps its children and text through a save.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx, type InlineImage, type Paragraph } from './index';
import { createFakeMeasurer, layoutDocumentModel } from './layout/index';
import { at } from './test-support/access';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const NS = [
	`xmlns:w="${W}"`,
	'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
	'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
	'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
	'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"',
	'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
].join(' ');
const EMU = 9525;

const xfrm = (x: number, y: number, cx: number, cy: number, child?: number[]) =>
	`<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/>${
		child
			? `<a:chOff x="${child[0]}" y="${child[1]}"/><a:chExt cx="${child[2]}" cy="${child[3]}"/>`
			: ''
	}</a:xfrm>`;

// A 300 x 150 px group: a 100 x 100 px picture at its left and a 180 x 60 px shape with text beside it.
const content =
	`<wpg:cNvGrpSpPr/><wpg:grpSpPr>${xfrm(0, 0, 300 * EMU, 150 * EMU, [0, 0, 300 * EMU, 150 * EMU])}</wpg:grpSpPr>` +
	`<pic:pic><pic:nvPicPr><pic:cNvPr id="6" name="Logo"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>${xfrm(0, 0, 100 * EMU, 100 * EMU)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
	`<wps:wsp><wps:cNvPr id="7" name="Title"/><wps:cNvSpPr txBox="1"/><wps:spPr>${xfrm(110 * EMU, 20 * EMU, 180 * EMU, 60 * EMU)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="44546A"/></a:solidFill></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>Cover title</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>`;
const graphic = `<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:wgp>${content}</wpg:wgp></a:graphicData></a:graphic>`;
const extent = `<wp:extent cx="${300 * EMU}" cy="${150 * EMU}"/>`;
const anchored = `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>${20 * EMU}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${10 * EMU}</wp:posOffset></wp:positionV>${extent}<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="8" name="Group 8"/><wp:cNvGraphicFramePr/>${graphic}</wp:anchor></w:drawing></w:r>`;
const inline = `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">${extent}<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="9" name="Group 9"/><wp:cNvGraphicFramePr/>${graphic}</wp:inline></w:drawing></w:r>`;

async function open(body: string) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/></Relationships>',
	);
	zip.file(
		'word/media/logo.png',
		Uint8Array.from(
			atob(
				'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
			),
			(c) => c.charCodeAt(0),
		),
	);
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
	);
	return loadDocx(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
}

const imageOf = (model: Awaited<ReturnType<typeof open>>['model']): InlineImage =>
	at((at(model.blocks, 0) as Paragraph).runs, 0).image!;

/** The laid body: the page, its paragraphs and the float objects it holds. */
async function laid(body: string) {
	const { model } = await open(body);
	const { pages } = layoutDocumentModel(model, createFakeMeasurer());
	const page = pages[0]!;
	const paragraphs = page.columns[0]!.blocks.filter((block) => block.kind === 'paragraph');
	return { model, page, paragraphs };
}

describe('Word drawing groups', () => {
	it('reads an anchored group into its picture and its shape with text, with its placement', async () => {
		const { model } = await open(`<w:p>${anchored}<w:r><w:t>Body</w:t></w:r></w:p>`);
		const image = imageOf(model);
		expect(image).toMatchObject({ anchored: true, widthPx: 300, heightPx: 150 });
		expect(image.placement).toMatchObject({ wrap: 'none', offsetXPx: 20, offsetYPx: 10 });
		const children = image.shape?.groupChildren ?? [];
		expect(children).toHaveLength(2);
		// The picture keeps its part, so it is drawn and saved with the group.
		expect(children[0]).toMatchObject({
			xPx: 0,
			yPx: 0,
			widthPx: 100,
			heightPx: 100,
			picture: { partName: 'word/media/logo.png', contentType: 'image/png' },
		});
		// The shape keeps its frame, its fill and its text.
		expect(children[1]).toMatchObject({
			xPx: 110,
			yPx: 20,
			widthPx: 180,
			heightPx: 60,
			identity: { name: 'Title' },
			shape: { preset: 'rect', fill: { kind: 'solid' }, text: ['Cover title'] },
		});
		expect(JSON.stringify(children[1]?.textBoxContent)).toContain('Cover title');
		expect(image.shape?.groupExtent).toEqual({ xPx: 0, yPx: 0, widthPx: 300, heightPx: 150 });
	});

	it('reads an inline group the same way, in the line rather than on the page', async () => {
		const { model } = await open(`<w:p>${inline}</w:p>`);
		const image = imageOf(model);
		expect(image.anchored).toBeFalsy();
		expect(image).toMatchObject({ widthPx: 300, heightPx: 150 });
		expect(image.shape?.groupChildren).toHaveLength(2);
		expect(image.shape?.groupChildren?.[1]?.shape?.text).toEqual(['Cover title']);
	});

	it('lays an anchored group out as a float at its offsets, drawn with its picture and its text box', async () => {
		const { page, paragraphs } = await laid(`<w:p>${anchored}<w:r><w:t>Body</w:t></w:r></w:p>`);
		const float = page.floats?.[0];
		expect(float).toMatchObject({
			widthPx: 300,
			heightPx: 150,
			xPx: page.marginLeftPx + 20,
			yPx: page.marginTopPx + 10,
			wrap: 'none',
			behindText: false,
		});
		// The drawing holds the picture and the shape's fill; its text is laid out apart, over the shape.
		expect(float?.chart?.groupShape).toBe(true);
		expect(float?.chart?.svg).toContain('docx-part:word/media/logo.png');
		expect(float?.chart?.svg).toContain('#44546A');
		expect(float?.groupTextBoxes).toHaveLength(1);
		const box = float!.groupTextBoxes![0]!;
		expect([box.xPx, box.yPx, box.widthPx, box.heightPx]).toEqual([110, 20, 180, 60]);
		const words = box.layout.blocks.flatMap((block) =>
			block.kind === 'paragraph'
				? block.lines.flatMap((line) => line.fragments.map((fragment) => fragment.text))
				: [],
		);
		expect(words.join('')).toBe('Cover title');
		// A wrap-none float does not move the text of its own paragraph.
		expect(paragraphs).toHaveLength(1);
	});

	it('lays an inline group out as an object that takes its size in the line', async () => {
		const { paragraphs } = await laid(`<w:p>${inline}<w:r><w:t>after</w:t></w:r></w:p>`);
		const line = (
			paragraphs[0] as {
				lines: {
					heightPx: number;
					fragments: {
						widthPx: number;
						text: string;
						object?: {
							widthPx: number;
							heightPx: number;
							chart?: { svg?: string };
							groupTextBoxes?: unknown[];
						};
					}[];
				}[];
			}
		).lines[0]!;
		const object = line.fragments.find((fragment) => fragment.object)!;
		expect([object.widthPx, object.object?.widthPx, object.object?.heightPx]).toEqual([
			300, 300, 150,
		]);
		expect(object.object?.chart?.svg).toContain('docx-part:word/media/logo.png');
		expect(object.object?.groupTextBoxes).toHaveLength(1);
		expect(line.heightPx).toBeGreaterThanOrEqual(150);
		const after = line.fragments.find((fragment) => fragment.text === 'after')!;
		expect(after.widthPx).toBeGreaterThan(0);
	});

	it('keeps the group markup when the paragraph around it is edited', async () => {
		const loaded = await open(`<w:p>${anchored}<w:r><w:t>Tip</w:t></w:r></w:p>`);
		const next = structuredClone(loaded.model);
		at((at(next.blocks, 0) as Paragraph).runs, 1).text = 'Tip: press F9';
		const saved = await loaded.save(next);
		const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string');
		expect(xml).toContain('Tip: press F9');
		expect(xml).toContain('<wpg:wgp>');
		expect(xml).toContain('Cover title');
		const again = imageOf((await loadDocx(saved)).model);
		expect(again.shape?.groupChildren).toHaveLength(2);
	});
});
