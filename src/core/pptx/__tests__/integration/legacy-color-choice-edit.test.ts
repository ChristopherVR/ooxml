/**
 * A shape fill written as a system (`a:sysClr`), preset (`a:prstClr`), scRGB (`a:scrgbClr`) or
 * HSL (`a:hslClr`) colour keeps that colour choice through a save while its colour is unchanged.
 * Changing the fill colour writes the new colour as `a:srgbClr`: the model edits these choices by
 * replacing them, and has no way to author a new system, preset, scRGB or HSL colour.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import type { PptxElement } from '../../index';
import { PptxHandler } from '../../index';

const fixture = fileURLToPath(new URL('../fixtures/table-paragraph-layout.pptx', import.meta.url));
const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';

const COLORS = {
	sys: '<a:sysClr val="windowText" lastClr="000000"/>',
	prst: '<a:prstClr val="red"/>',
	scrgb: '<a:scrgbClr r="0" g="100000" b="0"/>',
	hsl: '<a:hslClr hue="14400000" sat="100000" lum="50000"/>',
} as const;
type ColorKind = keyof typeof COLORS;
const KINDS = Object.keys(COLORS) as ColorKind[];

const shape = (id: number, kind: ColorKind) =>
	`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${kind}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${id * 914400}" y="914400"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill>${COLORS[kind]}</a:solidFill></p:spPr></p:sp>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${KINDS.map((kind, index) => shape(index + 2, kind)).join('')}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function deck(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/slides/slide1.xml', SLIDE);
	return zip.generateAsync({ type: 'uint8array' });
}

/** Load, let `edit` change the shapes, mark the slide dirty, save; each saved shape's solid fill. */
async function saveWith(
	edit: (shapes: Map<string, PptxElement>) => void,
): Promise<Record<string, string>> {
	const handler = new PptxHandler();
	const data = await handler.load(buffer(await deck()));
	const slide = data.slides[0];
	if (!slide) throw new Error('no slide');
	const shapes = new Map(
		slide.elements.filter((element) => element.type === 'shape').map((e) => [e.name ?? '', e]),
	);
	expect([...shapes.keys()].sort()).toStrictEqual([...KINDS].sort());
	edit(shapes);
	slide.isDirty = true;
	const saved = await handler.save(data.slides);
	const xml = await (await JSZip.loadAsync(saved)).file('ppt/slides/slide1.xml')!.async('string');
	const fills: Record<string, string> = {};
	for (const kind of KINDS) {
		const sp = new RegExp(`name="${kind}"[\\s\\S]*?</p:sp>`).exec(xml)?.[0] ?? '';
		fills[kind] = /<a:solidFill>([\s\S]*?)<\/a:solidFill>/.exec(sp)?.[1] ?? '';
	}
	return fills;
}

describe('system, preset, scRGB and HSL colour choices on edit', () => {
	it('keeps each colour choice while its colour is unchanged', async () => {
		const fills = await saveWith(() => {});
		expect(fills.sys).toMatch(/^<a:sysClr val="windowText" lastClr="000000"/);
		expect(fills.prst).toMatch(/^<a:prstClr val="red"/);
		expect(fills.scrgb).toMatch(/^<a:scrgbClr r="0" g="100000" b="0"/);
		expect(fills.hsl).toMatch(/^<a:hslClr hue="14400000" sat="100000" lum="50000"/);
	});

	it('writes a changed colour as sRGB in place of the original choice', async () => {
		const fills = await saveWith((shapes) => {
			for (const element of shapes.values()) {
				if (element.type !== 'shape') continue;
				element.shapeStyle = { ...element.shapeStyle, fillColor: '#123456' };
			}
		});
		for (const kind of KINDS) {
			expect(fills[kind], kind).toMatch(/^<a:srgbClr val="123456"(?:\s*\/>|><\/a:srgbClr>)$/);
		}
	});
});
