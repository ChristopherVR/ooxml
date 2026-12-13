/**
 * Fill, text and table constructs a dirty save rebuilds from the model: bullets that follow the
 * text's font, colour and size (`a:buFontTx`, `a:buClrTx`, `a:buSzTx`), a gradient's linear and
 * path settings (`a:lin`, `a:fillToRect`, `a:tileRect`, `@flip`, `@rotWithShape`), a picture
 * tile's alignment and flip (`ST_RectAlignment`, `ST_TileFlipMode`) and a table cell's 3D bevel
 * (`a:cell3D`). Each must come back as authored when the slide is rewritten without any edit, and
 * again on a dirty save of that result.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../index';

const fixture = fileURLToPath(
	new URL('../fixtures/e2e/accessibility-images.pptx', import.meta.url),
);
const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const xfrm = (x: number) =>
	`<a:xfrm><a:off x="${x}" y="457200"/><a:ext cx="1828800" cy="914400"/></a:xfrm>`;
const stops =
	'<a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst>';

const BULLETS = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Bullets"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(457200)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr marL="285750" indent="-285750"><a:buClrTx/><a:buSzTx/><a:buFontTx/><a:buChar char="&#8226;"/></a:pPr><a:r><a:rPr lang="en-US"/><a:t>Follows the text</a:t></a:r></a:p></p:txBody></p:sp>`;
const LINEAR = `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Linear"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(2743200)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:gradFill flip="xy" rotWithShape="1">${stops}<a:lin ang="2700000" scaled="1"/><a:tileRect l="-10000" t="-20000" r="-30000" b="-40000"/></a:gradFill></p:spPr></p:sp>`;
const PATH = `<p:sp><p:nvSpPr><p:cNvPr id="4" name="Path"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(5029200)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:gradFill rotWithShape="1">${stops}<a:path path="circle"><a:fillToRect l="50000" t="25000" r="50000" b="75000"/></a:path></a:gradFill></p:spPr></p:sp>`;
const TILED = `<p:pic><p:nvPicPr><p:cNvPr id="5" name="Tiled"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:tile tx="12700" ty="25400" sx="50000" sy="50000" flip="xy" algn="br"/></p:blipFill><p:spPr><a:xfrm><a:off x="457200" y="2286000"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
const CELL = `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Bevelled</a:t></a:r></a:p></a:txBody><a:tcPr><a:cell3D prstMaterial="metal"><a:bevel w="63500" h="25400" prst="angle"/><a:lightRig rig="threePt" dir="t"/></a:cell3D></a:tcPr></a:tc>`;
const TABLE = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="6" name="Table"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="2743200" y="2286000"/><a:ext cx="2286000" cy="370840"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="2286000"/></a:tblGrid><a:tr h="370840">${CELL}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${BULLETS}${LINEAR}${PATH}${TILED}${TABLE}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function deck(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/slides/slide1.xml', SLIDE);
	return zip.generateAsync({ type: 'uint8array' });
}

async function save(bytes: Uint8Array): Promise<Uint8Array> {
	const handler = new PptxHandler();
	const data = await handler.load(buffer(bytes));
	for (const slide of data.slides) slide.isDirty = true;
	return handler.save(data.slides);
}

const slideXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('ppt/slides/slide1.xml')!.async('string');

/** The element named `name` (start tag through its end) whose start tag matches `attributes`. */
const element = (xml: string, name: string) =>
	xml.match(new RegExp(`<${name}\\b[^>]*?(?:/>|>[\\s\\S]*?</${name}>)`))?.[0] ?? '';

function expectConstructs(xml: string): void {
	const bullets = element(xml, 'a:pPr');
	for (const name of ['a:buClrTx', 'a:buSzTx', 'a:buFontTx']) expect(bullets).toContain(`<${name}`);
	const [linear, path] = [...xml.matchAll(/<a:gradFill\b[\s\S]*?<\/a:gradFill>/g)].map(([g]) => g);
	expect(linear).toMatch(/^<a:gradFill\b(?=[^>]*flip="xy")(?=[^>]*rotWithShape="1")/);
	expect(linear).toMatch(/<a:lin\b(?=[^>]*ang="2700000")(?=[^>]*scaled="1")/);
	expect(linear).toMatch(
		/<a:tileRect\b(?=[^>]*l="-10000")(?=[^>]*t="-20000")(?=[^>]*r="-30000")(?=[^>]*b="-40000")/,
	);
	expect(path).toMatch(/<a:path\b[^>]*path="circle"/);
	expect(path).toMatch(
		/<a:fillToRect\b(?=[^>]*l="50000")(?=[^>]*t="25000")(?=[^>]*r="50000")(?=[^>]*b="75000")/,
	);
	expect(xml).toMatch(/<a:tile\b(?=[^>]*flip="xy")(?=[^>]*algn="br")(?=[^>]*sx="50000")/);
	expect(xml).toMatch(/<a:cell3D\b[^>]*prstMaterial="metal"/);
	expect(element(xml, 'a:cell3D')).toMatch(/<a:bevel\b(?=[^>]*w="63500")(?=[^>]*prst="angle")/);
}

describe('fill, text and table constructs through a dirty save', () => {
	it('keeps follow-text bullets, gradient settings, tile alignment and cell bevels', async () => {
		expectConstructs(await slideXml(await save(await deck())));
	});

	it('keeps them through a second dirty save of the saved deck', async () => {
		expectConstructs(await slideXml(await save(await save(await deck()))));
	});
});
