/**
 * Editing a shape's gradient through the model rewrites its shade on save: a linear gradient's
 * angle and scaled flag (`a:lin`), and a path gradient's focus rectangle (`a:path/a:fillToRect`).
 * Each edit reloads as the value that was set.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import type { PptxElement, PptxSlide } from '../../index';
import { PptxHandler } from '../../index';

const fixture = fileURLToPath(new URL('../fixtures/table-paragraph-layout.pptx', import.meta.url));
const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const STOPS =
	'<a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst>';

const shape = (id: number, name: string, shade: string) =>
	`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${id * 914400}" y="914400"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:gradFill rotWithShape="1">${STOPS}${shade}</a:gradFill></p:spPr></p:sp>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shape(2, 'linear', '<a:lin ang="0" scaled="1"/>')}${shape(3, 'path', '<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>')}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function deck(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/slides/slide1.xml', SLIDE);
	return zip.generateAsync({ type: 'uint8array' });
}

function named(slide: PptxSlide | undefined, name: string): PptxElement {
	const found = slide?.elements.find((element) => element.name === name);
	if (!found || found.type !== 'shape') throw new Error(`no shape ${name}`);
	return found;
}

async function editAndSave(
	edit: (linear: PptxElement, path: PptxElement) => void,
): Promise<{ xml: string; reloaded: PptxSlide | undefined }> {
	const handler = new PptxHandler();
	const data = await handler.load(buffer(await deck()));
	const slide = data.slides[0];
	if (!slide) throw new Error('no slide');
	edit(named(slide, 'linear'), named(slide, 'path'));
	slide.isDirty = true;
	const saved = await handler.save(data.slides);
	const xml = await (await JSZip.loadAsync(saved)).file('ppt/slides/slide1.xml')!.async('string');
	const reloaded = (await new PptxHandler().load(buffer(saved))).slides[0];
	return { xml, reloaded };
}

const shapeXml = (xml: string, name: string) =>
	new RegExp(`name="${name}"[\\s\\S]*?</p:sp>`).exec(xml)?.[0] ?? '';
const styleOf = (element: PptxElement) =>
	element.type === 'shape' ? element.shapeStyle : undefined;

describe('gradient shade edits', () => {
	it('writes an edited linear gradient angle and scaled flag', async () => {
		const { xml, reloaded } = await editAndSave((linear) => {
			if (linear.type !== 'shape') return;
			linear.shapeStyle = {
				...linear.shapeStyle,
				fillGradientAngle: 45,
				fillGradientScaled: false,
			};
		});
		expect(shapeXml(xml, 'linear')).toMatch(/<a:lin ang="2700000" scaled="0"(?:\s*\/>|><\/a:lin>)/);
		expect(styleOf(named(reloaded, 'linear'))).toMatchObject({
			fillGradientAngle: 45,
			fillGradientScaled: false,
		});
	});

	it('writes an edited path gradient focus rectangle', async () => {
		const { xml, reloaded } = await editAndSave((_linear, path) => {
			if (path.type !== 'shape') return;
			path.shapeStyle = {
				...path.shapeStyle,
				fillGradientFillToRect: { l: 0, t: 1, r: 1, b: 0 },
			};
		});
		expect(shapeXml(xml, 'path')).toMatch(
			/<a:path path="circle"><a:fillToRect l="0" t="100000" r="100000" b="0"(?:\s*\/>|><\/a:fillToRect>)<\/a:path>/,
		);
		expect(styleOf(named(reloaded, 'path'))?.fillGradientFillToRect).toStrictEqual({
			l: 0,
			t: 1,
			r: 1,
			b: 0,
		});
	});

	it('keeps both shades as authored when the gradient is not edited', async () => {
		const { xml } = await editAndSave(() => {});
		expect(shapeXml(xml, 'linear')).toMatch(/<a:lin ang="0" scaled="1"/);
		expect(shapeXml(xml, 'path')).toMatch(/<a:fillToRect l="50000" t="50000" r="50000" b="50000"/);
	});
});
