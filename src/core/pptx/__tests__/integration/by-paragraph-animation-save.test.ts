/**
 * A by-paragraph build saves as PowerPoint writes it: one effect per paragraph
 * step, each aimed at its paragraphs through `p:txEl/p:pRg`, with a
 * `p:bldP build="p"` entry for the shape. It reads back as one editor
 * animation and as one native effect per step, and survives a second save.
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
const para = (text: string, level = 0) =>
	`<a:p>${level > 0 ? `<a:pPr lvl="${level}"/>` : ''}<a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="4" name="Agenda"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="5486400" cy="2743200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${para('Welcome')}${para('Results')}${para('Revenue up', 1)}${para('Next steps')}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function deck(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/slides/slide1.xml', SLIDE);
	return zip.generateAsync({ type: 'uint8array' });
}

async function slideXml(bytes: Uint8Array): Promise<string> {
	return (await JSZip.loadAsync(bytes)).file('ppt/slides/slide1.xml')!.async('string');
}

const paragraphTargets = (xml: string) =>
	[...xml.matchAll(/<p:pRg st="(\d+)" end="(\d+)"/g)].map((match) => `${match[1]}-${match[2]}`);

async function saveWithBuild(): Promise<Uint8Array> {
	const handler = new PptxHandler();
	const data = await handler.load(buffer(await deck()));
	const slide = data.slides[0]!;
	const shape = slide.elements.find((element) => element.name === 'Agenda')!;
	slide.animations = [
		{
			elementId: shape.id,
			entrance: 'fadeIn',
			durationMs: 500,
			trigger: 'onClick',
			sequence: 'byParagraph',
		},
	];
	slide.isDirty = true;
	return handler.save(data.slides);
}

describe('by-paragraph animation save', () => {
	it('writes one click step per first-level paragraph', async () => {
		const xml = await slideXml(await saveWithBuild());
		// Each behaviour of a step targets the step's paragraphs; "Revenue up" is
		// a second-level paragraph, so it builds with "Results".
		expect([...new Set(paragraphTargets(xml))]).toStrictEqual(['0-0', '1-2', '3-3']);
		expect(xml.match(/presetClass="entr"/g)).toHaveLength(3);
		expect(xml.match(/nodeType="clickEffect"/g)).toHaveLength(3);
		expect(xml).toMatch(/<p:bldP\b(?=[^>]*spid="4")(?=[^>]*grpId="0")(?=[^>]*build="p")/);
	});

	it('reads back as one editor animation and one native effect per step', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(buffer(await saveWithBuild()));
		const slide = data.slides[0]!;
		expect(slide.animations).toHaveLength(1);
		expect(slide.animations?.[0]).toMatchObject({ entrance: 'fadeIn', sequence: 'byParagraph' });
		const steps = (slide.nativeAnimations ?? []).filter((effect) => effect.presetClass === 'entr');
		expect(steps.map((effect) => effect.textTarget)).toStrictEqual([
			{ type: 'pRg', start: 0, end: 1 },
			{ type: 'pRg', start: 1, end: 3 },
			{ type: 'pRg', start: 3, end: 4 },
		]);
	});

	it('keeps the steps through a second save that retimes them', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(buffer(await saveWithBuild()));
		const slide = data.slides[0]!;
		slide.animations = slide.animations!.map((animation) => ({ ...animation, durationMs: 900 }));
		slide.isDirty = true;
		const xml = await slideXml(await handler.save(data.slides));
		expect([...new Set(paragraphTargets(xml))]).toStrictEqual(['0-0', '1-2', '3-3']);
		expect(
			xml.match(/presetClass="entr"[^>]*dur="900"|dur="900"[^>]*presetClass="entr"/g),
		).toHaveLength(3);
		expect(xml.match(/<p:bldP\b/g)).toHaveLength(1);
	});
});
