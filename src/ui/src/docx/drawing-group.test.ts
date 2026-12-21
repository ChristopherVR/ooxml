// @vitest-environment jsdom
// A Word drawing group (a picture and a shape with text, as a cover or header template holds them)
// is drawn on Print Layout pages from the group shape: an anchored group is a float with its
// picture and its text over the shape, an inline group sits in its line.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from 'ooxml-core/docx';
import { layoutDocumentModel } from 'ooxml-core/docx/layout';
import { renderPrintLayout } from './print-layout';

const measurer = { widthOf: (text: string) => text.length * 7, lineHeightOf: () => 20 };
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

async function render(body: string) {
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
	const { model } = await loadDocx(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
	return renderPrintLayout(layoutDocumentModel(model, measurer), () => 'blob:picture').element;
}

const textOf = (element: Element) =>
	[...element.querySelectorAll('.dve-print-text-box-text span')]
		.map((span) => span.textContent)
		.join('');

describe('Word drawing groups on Print Layout pages', () => {
	it('draws an anchored group as a float at its offsets, with its picture, its shape and its text', async () => {
		const element = await render(`<w:p>${anchored}<w:r><w:t>Body</w:t></w:r></w:p>`);
		const floats = element.querySelectorAll<HTMLElement>('.dve-print-float');
		expect(floats).toHaveLength(1);
		const group = floats[0]!;
		// At the paragraph's text origin (96 px margins) plus the 20 and 10 px offsets, the group's own size.
		expect([group.style.left, group.style.top, group.style.width, group.style.height]).toEqual([
			'116px',
			'106px',
			'300px',
			'150px',
		]);
		// The picture is a child image of the group's drawing, at its place in the group, from its part.
		const picture = group.querySelector('svg image');
		expect(picture?.getAttribute('href')).toBe('blob:picture');
		expect([picture?.getAttribute('width'), picture?.getAttribute('height')]).toEqual([
			'100',
			'100',
		]);
		// The shape with text is a filled rectangle at its place in the group, its text drawn over it.
		const rect = group.querySelector('svg rect');
		expect(rect?.getAttribute('fill')).toBe('#44546A');
		expect(rect?.closest('g[transform]')?.getAttribute('transform')).toBe('translate(110 20)');
		expect(textOf(group)).toBe('Cover title');
		expect(group.querySelector('.dve-print-text-box')).not.toBeNull();
	});

	it('draws an inline group in its line, with the same children', async () => {
		const element = await render(`<w:p>${inline}<w:r><w:t>after</w:t></w:r></w:p>`);
		expect(element.querySelectorAll('.dve-print-float')).toHaveLength(0);
		const line = element.querySelector<HTMLElement>('.dve-print-line')!;
		const group = line.querySelector<HTMLElement>('.dve-print-shape')!;
		expect([group.style.width, group.style.height]).toEqual(['300px', '150px']);
		expect(group.querySelector('svg image')?.getAttribute('href')).toBe('blob:picture');
		expect(group.querySelector('svg rect')?.getAttribute('fill')).toBe('#44546A');
		expect(textOf(group)).toBe('Cover title');
		// The line is as tall as the group, and the text after it is drawn in the same line.
		expect(parseFloat(line.style.height)).toBeGreaterThanOrEqual(150);
		expect(line.textContent).toContain('after');
	});
});
