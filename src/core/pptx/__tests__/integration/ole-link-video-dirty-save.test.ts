/**
 * Linked media a dirty save must keep: an automatically updated OLE link
 * (`p:oleObj/p:link/@updateAutomatic="1"`) and a video picture's file reference
 * (`p:nvPr/a:videoFile/@r:link`) to an external clip, each with its external relationship. Both
 * must come back as authored after every slide is saved dirty, and again from that result.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../index';

const fixture = fileURLToPath(
	new URL('../fixtures/e2e/accessibility-images.pptx', import.meta.url),
);
const CLIP = 'https://example.com/clip.mp4';
const WORKBOOK = 'file:///C:/budget.xlsx';
const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const picture = (id: number, name: string) =>
	`<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${name}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2286000" cy="1714500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
const OLE = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Linked Sheet"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="2286000" cy="1714500"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj progId="Excel.Sheet.12" showAsIcon="0" imgW="2286000" imgH="1714500"><p:link r:id="rId3" updateAutomatic="1"/>${picture(0, 'Preview')}</p:oleObj></a:graphicData></a:graphic></p:graphicFrame>`;
const VIDEO = `<p:pic><p:nvPicPr><p:cNvPr id="3" name="Clip"><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr><a:videoFile r:link="rId4"/></p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="4572000" y="914400"/><a:ext cx="2286000" cy="1714500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${OLE}${VIDEO}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="${REL}/image" Target="../media/image1.png"/><Relationship Id="rId3" Type="${REL}/oleObject" Target="${WORKBOOK}" TargetMode="External"/><Relationship Id="rId4" Type="${REL}/video" Target="${CLIP}" TargetMode="External"/></Relationships>`;

async function deck(): Promise<ArrayBuffer> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/slides/slide1.xml', SLIDE);
	zip.file('ppt/slides/_rels/slide1.xml.rels', RELS);
	const bytes = await zip.generateAsync({ type: 'uint8array' });
	return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}

async function save(bytes: ArrayBuffer): Promise<ArrayBuffer> {
	const handler = new PptxHandler();
	const data = await handler.load(bytes);
	for (const slide of data.slides) slide.isDirty = true;
	const saved = await handler.save(data.slides);
	return saved.buffer.slice(saved.byteOffset, saved.byteOffset + saved.byteLength) as ArrayBuffer;
}

/** The external relationship target `id` points to in the saved slide's relationships. */
function target(rels: string, id: string | undefined): string | undefined {
	const tag = [...rels.matchAll(/<Relationship\b[^>]*>/g)]
		.map(([relationship]) => relationship)
		.find((relationship) => relationship.includes(`Id="${id}"`));
	return tag?.includes('TargetMode="External"') ? tag.match(/Target="([^"]+)"/)?.[1] : undefined;
}

async function expectSaved(bytes: ArrayBuffer): Promise<void> {
	const zip = await JSZip.loadAsync(bytes);
	const slide = await zip.file('ppt/slides/slide1.xml')!.async('string');
	const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string');
	const link = slide.match(/<p:link\b[^>]*>/)?.[0] ?? '';
	expect(link).toContain('updateAutomatic="1"');
	expect(target(rels, link.match(/r:id="([^"]+)"/)?.[1])).toBe(WORKBOOK);
	const video = slide.match(/<a:videoFile\b[^>]*>/)?.[0] ?? '';
	expect(target(rels, video.match(/r:link="([^"]+)"/)?.[1])).toBe(CLIP);
}

describe('linked OLE objects and videos through a dirty save', () => {
	it('keeps an automatic OLE link and a linked video file with their targets', async () => {
		await expectSaved(await save(await deck()));
	});

	it('keeps them through a second dirty save of the saved deck', async () => {
		await expectSaved(await save(await save(await deck())));
	});
});
