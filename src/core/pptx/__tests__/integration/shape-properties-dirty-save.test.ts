/**
 * Shape-level properties a dirty save writes back without an edit: the non-visual property
 * containers with their locks (`p:cNvPr`, `p:cNvSpPr`, `p:cNvPicPr`, `p:cNvGrpSpPr`), a
 * connector's connection sites (`a:stCxn`, `a:endCxn`), a picture's signed source crop
 * (`a:srcRect`), an effect list's `a:fillOverlay` and a body's distributed anchoring
 * (`a:bodyPr/@anchor="dist"`).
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
const xfrm = (x: number, y: number, cx = 1828800, cy = 914400) =>
	`<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;
const rect = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
const body = (anchor: string, text: string) =>
	`<p:txBody><a:bodyPr anchor="${anchor}"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></p:txBody>`;

const BOX = `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Distributed box" descr="Box description" title="Box title"/><p:cNvSpPr txBox="1"><a:spLocks noGrp="1" noRot="1"/></p:cNvSpPr><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(457200, 457200)}${rect}<a:solidFill><a:srgbClr val="DDEEFF"/></a:solidFill><a:effectLst><a:fillOverlay blend="mult"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:fillOverlay></a:effectLst></p:spPr>${body('dist', 'Distributed')}</p:sp>`;
const TARGET = `<p:sp><p:nvSpPr><p:cNvPr id="4" name="Target"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(4572000, 457200)}${rect}</p:spPr>${body('just', 'Justified')}</p:sp>`;
const CONNECTOR = `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="5" name="Connector"/><p:cNvCxnSpPr><a:cxnSpLocks noMove="1"/><a:stCxn id="3" idx="3"/><a:endCxn id="4" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(2286000, 914400, 2286000, 0)}<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></p:spPr></p:cxnSp>`;
const PICTURE = `<p:pic><p:nvPicPr><p:cNvPr id="6" name="Cropped picture"/><p:cNvPicPr preferRelativeResize="0"><a:picLocks noChangeAspect="1" noCrop="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:srcRect l="-10000" t="5000" r="12500" b="-2500"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(457200, 2743200)}${rect}</p:spPr></p:pic>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="Locked group"/><p:cNvGrpSpPr><a:grpSpLocks noUngrp="1"/></p:cNvGrpSpPr><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="6400800" cy="1371600"/><a:chOff x="0" y="0"/><a:chExt cx="6400800" cy="1371600"/></a:xfrm></p:grpSpPr>${BOX}${TARGET}</p:grpSp>${CONNECTOR}${PICTURE}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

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

async function dirtySave(bytes: Uint8Array): Promise<string> {
	const saved = await save(bytes);
	return (await JSZip.loadAsync(saved)).file('ppt/slides/slide1.xml')!.async('string');
}

const element = (xml: string, tag: string, name: string) => {
	const match = new RegExp(
		`<${tag}\\b[^>]*>(?:(?!</${tag}>)[\\s\\S])*?name="${name}"[\\s\\S]*?</${tag}>`,
	).exec(xml);
	if (!match) throw new Error(`no ${tag} named ${name}`);
	return match[0];
};

describe('shape properties through a dirty save', () => {
	it('keeps non-visual properties and locks, connection sites, crop, fill overlay and anchors', async () => {
		const xml = await dirtySave(await deck());
		const group = element(xml, 'p:grpSp', 'Locked group');
		expect(group).toMatch(/<p:cNvGrpSpPr>\s*<a:grpSpLocks\b[^>]*noUngrp="1"/);

		const box = element(xml, 'p:sp', 'Distributed box');
		expect(box).toMatch(/<p:cNvPr\b[^>]*descr="Box description"/);
		expect(box).toMatch(/<p:cNvPr\b[^>]*title="Box title"/);
		expect(box).toMatch(/<p:cNvSpPr\b[^>]*txBox="1"/);
		expect(box).toMatch(/<a:spLocks\b(?=[^>]*noGrp="1")(?=[^>]*noRot="1")/);
		expect(box).toMatch(/<a:fillOverlay\b[^>]*blend="mult"[^>]*>[\s\S]*?val="FF0000"/);
		expect(box).toMatch(/<a:bodyPr\b[^>]*anchor="dist"/);
		expect(element(xml, 'p:sp', 'Target')).toMatch(/<a:bodyPr\b[^>]*anchor="just"/);

		const connector = element(xml, 'p:cxnSp', 'Connector');
		expect(connector).toMatch(/<a:cxnSpLocks\b[^>]*noMove="1"/);
		expect(connector).toMatch(/<a:stCxn\b(?=[^>]*id="3")(?=[^>]*idx="3")/);
		expect(connector).toMatch(/<a:endCxn\b(?=[^>]*id="4")(?=[^>]*idx="1")/);

		const picture = element(xml, 'p:pic', 'Cropped picture');
		expect(picture).toMatch(/<p:cNvPicPr\b[^>]*preferRelativeResize="0"/);
		expect(picture).toMatch(/<a:picLocks\b(?=[^>]*noChangeAspect="1")(?=[^>]*noCrop="1")/);
		expect(picture).toMatch(
			/<a:srcRect\b(?=[^>]*l="-10000")(?=[^>]*t="5000")(?=[^>]*r="12500")(?=[^>]*b="-2500")/,
		);
	});

	it('writes the same shapes again from the saved deck', async () => {
		const xml = await dirtySave(await save(await deck()));
		expect(element(xml, 'p:grpSp', 'Locked group')).toMatch(/noUngrp="1"/);
		const box = element(xml, 'p:sp', 'Distributed box');
		expect(box).toMatch(/<a:bodyPr\b[^>]*anchor="dist"/);
		expect(box).toMatch(/<a:fillOverlay\b[^>]*blend="mult"/);
		expect(box).toMatch(/<a:spLocks\b[^>]*noGrp="1"/);
		expect(element(xml, 'p:cxnSp', 'Connector')).toMatch(
			/<a:stCxn\b[^>]*id="3"[\s\S]*<a:endCxn\b[^>]*id="4"/,
		);
		const picture = element(xml, 'p:pic', 'Cropped picture');
		expect(picture).toMatch(/preferRelativeResize="0"/);
		expect(picture).toMatch(/<a:srcRect\b[^>]*l="-10000"/);
	});

	it('writes a changed preferRelativeResize on a loaded picture and reloads it', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(buffer(await deck()));
		const picture = data.slides[0]?.elements.find(
			(candidate) => candidate.type === 'picture' && candidate.name === 'Cropped picture',
		) as { preferRelativeResize?: boolean } | undefined;
		expect(picture?.preferRelativeResize).toBe(false);
		picture!.preferRelativeResize = true;
		data.slides[0]!.isDirty = true;
		const saved = await handler.save(data.slides);
		const xml = await (await JSZip.loadAsync(saved)).file('ppt/slides/slide1.xml')!.async('string');
		const written = element(xml, 'p:pic', 'Cropped picture');
		expect(written).toMatch(/<p:cNvPicPr\b[^>]*preferRelativeResize="1"/);
		expect(written).toMatch(/<a:picLocks\b(?=[^>]*noChangeAspect="1")(?=[^>]*noCrop="1")/);
		const reloaded = await new PptxHandler().load(buffer(saved));
		const again = reloaded.slides[0]?.elements.find(
			(candidate) => candidate.name === 'Cropped picture',
		) as { preferRelativeResize?: boolean } | undefined;
		expect(again?.preferRelativeResize).toBe(true);
	});
});
