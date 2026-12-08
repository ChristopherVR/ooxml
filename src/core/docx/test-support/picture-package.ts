// Small Word packages holding a real 8 x 4 PNG, for picture parsing, layout and PDF export tests.
import JSZip from 'jszip';
import { encodePng } from '../../drawingml/raster-encode';

export const PICTURE_NS =
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
	'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
	'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ' +
	'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" ' +
	'xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" ' +
	'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" ' +
	'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

/** An 8 x 4 PNG: red on the left half, blue on the right. */
export function testPng(): Uint8Array {
	const rgb = new Uint8Array(8 * 4 * 3);
	for (let y = 0; y < 4; y++)
		for (let x = 0; x < 8; x++) rgb.set(x < 4 ? [255, 0, 0] : [0, 0, 255], (y * 8 + x) * 3);
	return encodePng(8, 4, rgb);
}

/** A `pic:pic` naming `rId1`, with `spPr` children and `a:blip` children. */
export function picXml(spPr = '', blip = '', size = { cx: 1524000, cy: 762000 }): string {
	return (
		`<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr>` +
		`<pic:blipFill><a:blip r:embed="rId1">${blip}</a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
		`<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${size.cx}" cy="${size.cy}"/></a:xfrm>` +
		`<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${spPr}</pic:spPr></pic:pic>`
	);
}

/** An inline picture run: 160 x 80 px, with the given effect extent (EMU). */
export function inlinePicture(spPr = '', blip = '', extent = { l: 0, t: 0, r: 0, b: 0 }): string {
	return (
		`<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
		`<wp:extent cx="1524000" cy="762000"/>` +
		`<wp:effectExtent l="${extent.l}" t="${extent.t}" r="${extent.r}" b="${extent.b}"/>` +
		`<wp:docPr id="1" name="Picture 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
		`${picXml(spPr, blip)}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
	);
}

/** A drawing run holding `graphicData` of `uri`, inline at `cx` x `cy` EMU. */
export function inlineGraphic(uri: string, data: string, cx = 2857500, cy = 1524000): string {
	return (
		`<w:r><w:drawing><wp:inline><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="7" name="Drawing"/>` +
		`<a:graphic><a:graphicData uri="${uri}">${data}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
	);
}

/** A package whose body is `body` and whose `rId1` is the test PNG. */
export async function picturePackage(
	body: string,
	sectionProperties = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>',
): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	zip.file(
		'word/document.xml',
		`<?xml version="1.0"?><w:document ${PICTURE_NS}><w:body>${body}<w:sectPr>${sectionProperties}</w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>',
	);
	zip.file('word/media/image1.png', testPng());
	return zip.generateAsync({ type: 'uint8array' });
}

/** A floating picture run: `cx` x `cy` EMU at `h`, `v` (`relativeFrom` and offset in points). */
export function anchoredPicture(options: {
	id: number;
	h: [string, number];
	v: [string, number];
	cx?: number;
	cy?: number;
	wrap?: string;
	attributes?: string;
}): string {
	const { id, h, v, cx = 1524000, cy = 1016000 } = options;
	return (
		`<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="${251658240 + id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1" ${options.attributes ?? ''}>` +
		`<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="${h[0]}"><wp:posOffset>${h[1] * 12700}</wp:posOffset></wp:positionH>` +
		`<wp:positionV relativeFrom="${v[0]}"><wp:posOffset>${v[1] * 12700}</wp:posOffset></wp:positionV>` +
		`<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>${options.wrap ?? '<wp:wrapSquare wrapText="bothSides"/>'}` +
		`<wp:docPr id="${id}" name="Picture ${id}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
		`${picXml('', '', { cx, cy })}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
	);
}

const WPG_URI = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';

/** A `wps:wsp` group member: a preset shape at (x, y) px, sized w x h px, with a fill and text. */
export function groupShapeXml(
	id: number,
	preset: string,
	[x, y, w, h]: [number, number, number, number],
	fill: string,
	text = '',
): string {
	const emu = (px: number) => Math.round(px * 9525);
	const body = text
		? `<wps:txbx><w:txbxContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:txbxContent></wps:txbx>`
		: '';
	return (
		`<wps:wsp><wps:cNvPr id="${id}" name="Shape ${id}"/><wps:cNvSpPr/><wps:spPr>` +
		`<a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>` +
		`<a:prstGeom prst="${preset}"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>` +
		`</wps:spPr>${body}<wps:bodyPr/></wps:wsp>`
	);
}

/**
 * An inline drawing group, 240 x 120 px: a red rectangle (0, 0, 100 x 100), the test picture
 * (120, 10, 100 x 50) and a blue ellipse with text (120, 70, 100 x 40), in that order.
 */
export function groupDrawing(): string {
	const emu = (px: number) => Math.round(px * 9525);
	const picture = picXml('', '', { cx: emu(100), cy: emu(50) }).replace(
		'<a:off x="0" y="0"/>',
		`<a:off x="${emu(120)}" y="${emu(10)}"/>`,
	);
	return inlineGraphic(
		WPG_URI,
		`<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(240)}" cy="${emu(120)}"/>` +
			`<a:chOff x="0" y="0"/><a:chExt cx="${emu(240)}" cy="${emu(120)}"/></a:xfrm></wpg:grpSpPr>` +
			groupShapeXml(2, 'rect', [0, 0, 100, 100], 'FF0000') +
			picture +
			groupShapeXml(4, 'ellipse', [120, 70, 100, 40], '0000FF', 'Hello') +
			'</wpg:wgp>',
		emu(240),
		emu(120),
	);
}
