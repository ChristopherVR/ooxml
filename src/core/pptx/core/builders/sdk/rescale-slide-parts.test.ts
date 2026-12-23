import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { PptxData } from '../../../index';
import { NS } from '../../../../xml/index';
import { PptxHandler } from '../../PptxHandler';
import { fitSlideSize } from '../../utils/slide-size-fit';
import { importSlidePackage } from './import-slide-package';
import { PresentationBuilder } from './PresentationBuilder';
import { rescaleSlideParts } from './rescale-slide-parts';
import type { SlideBuilder } from './SlideBuilder';

const WIDE = { width: 12192000, height: 6858000 };
const STANDARD = { width: 9144000, height: 6858000 };

async function deck(
	size: { width: number; height: number },
	build: (slide: SlideBuilder) => unknown,
) {
	const { handler, data, createSlide } = await PresentationBuilder.create(size);
	const slide = createSlide('Blank');
	build(slide);
	data.slides = [slide.build()];
	try {
		return await handler.save(data.slides);
	} finally {
		handler.dispose();
	}
}
async function load(bytes: Uint8Array): Promise<PptxData> {
	const handler = new PptxHandler();
	try {
		return await handler.load(new Uint8Array(bytes).buffer);
	} finally {
		handler.dispose();
	}
}
/** Rescales one part written as `<root>body</root>` from 16:9 to 4:3: 0.75 of the size, 857250 down. */
async function fitted(root: string, body: string, from = WIDE, to = STANDARD): Promise<string> {
	const zip = new JSZip();
	const declarations = `xmlns:p="${NS.p}" xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"`;
	zip.file('ppt/part.xml', `<${root} ${declarations}>${body}</${root}>`);
	const fit = fitSlideSize(from, to, 'ensureFit');
	await rescaleSlideParts(zip, ['ppt/part.xml'], {
		fit,
		fractionX: (from.width * fit.scale) / to.width,
		fractionY: (from.height * fit.scale) / to.height,
	});
	return zip.file('ppt/part.xml')!.async('string');
}
const tree = (body: string) => `<p:cSld><p:spTree>${body}</p:spTree></p:cSld>`;
const FRAME = '<a:off x="1000000" y="2000000"/><a:ext cx="4000000" cy="800000"/>';
const FITTED = '<a:off x="750000" y="2357250"/><a:ext cx="3000000" cy="600000"/>';

describe('slides imported into a deck of another size', () => {
	it.each([
		['16:9 into 4:3', WIDE, STANDARD, 0.75],
		['4:3 into 16:9', STANDARD, WIDE, 1],
	] as const)('scales and centres %s', async (_name, from, to, scale) => {
		const source = await deck(from, (slide) =>
			slide.addText('Imported', { x: 100, y: 80, width: 400, height: 60, fontSize: 24 }),
		);
		const destination = await deck(to, (slide) => slide.addText('Destination'));
		const before = await JSZip.loadAsync(destination);
		const result = await importSlidePackage(destination, source);
		const after = await JSZip.loadAsync(result.bytes);
		for (const path of ['ppt/slides/slide1.xml', 'ppt/slideMasters/slideMaster1.xml'])
			expect(await after.file(path)!.async('string')).toBe(
				await before.file(path)!.async('string'),
			);

		const loaded = await load(result.bytes);
		expect(loaded).toMatchObject({ width: to.width / 9525, height: to.height / 9525 });
		const text = loaded.slides[1]!.elements.find(({ type }) => type === 'text')!;
		const left = (to.width - from.width * scale) / 2 / 9525;
		const top = (to.height - from.height * scale) / 2 / 9525;
		expect(text.x).toBeCloseTo(100 * scale + left, 0);
		expect(text.y).toBeCloseTo(80 * scale + top, 0);
		expect(text.width).toBeCloseTo(400 * scale, 0);
		expect(text.height).toBeCloseTo(60 * scale, 0);

		const handler = new PptxHandler();
		const data = await handler.load(new Uint8Array(result.bytes).buffer);
		const reopened = await load(await handler.save(data.slides));
		handler.dispose();
		expect(reopened.slides[1]!.elements[0]!.x).toBeCloseTo(text.x, 0);
	});

	it('gives a placeholder without a frame the scaled frame of its layout', async () => {
		const source = await JSZip.loadAsync(await deck(WIDE, () => undefined));
		const rels = await source.file('ppt/slides/_rels/slide1.xml.rels')!.async('string');
		const layout = `ppt/${/slideLayouts\/slideLayout\d+\.xml/u.exec(rels)![0]}`;
		const title = (frame: string, body: string) =>
			`<p:sp><p:nvSpPr><p:cNvPr id="9" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr>${frame}</p:spPr><p:txBody><a:bodyPr/>${body}</p:txBody></p:sp></p:spTree>`;
		for (const [path, shape] of [
			[
				layout,
				title(
					`<a:xfrm>${FRAME}</a:xfrm>`,
					'<a:lstStyle><a:lvl1pPr><a:defRPr sz="4000"/></a:lvl1pPr></a:lstStyle><a:p/>',
				),
			],
			[
				'ppt/slides/slide1.xml',
				title('', '<a:lstStyle/><a:p><a:r><a:rPr/><a:t>Title</a:t></a:r></a:p>'),
			],
		] as const) {
			const xml = await source.file(path)!.async('string');
			source.file(path, xml.replace('</p:spTree>', shape));
		}
		const bytes = await source.generateAsync({ type: 'uint8array' });
		const result = await importSlidePackage(
			await deck(STANDARD, (target) => target.addText('Destination')),
			bytes,
		);
		const placed = (await load(result.bytes)).slides[1]!.elements[0]!;
		expect(placed.x).toBeCloseTo(750000 / 9525, 0);
		expect(placed.y).toBeCloseTo(2357250 / 9525, 0);
		expect(placed.width).toBeCloseTo(3000000 / 9525, 0);
		expect(placed).toMatchObject({ textSegments: [{ style: { fontSize: 40 } }] });
	});

	it('refuses a slide size outside the bounds of the format', async () => {
		const zip = await JSZip.loadAsync(await deck(WIDE, (slide) => slide.addText('x')));
		const xml = await zip.file('ppt/presentation.xml')!.async('string');
		zip.file('ppt/presentation.xml', xml.replace(/(<p:sldSz [^>]*cx=")\d+/u, '$10'));
		await expect(
			importSlidePackage(
				await deck(STANDARD, (slide) => slide.addText('y')),
				await zip.generateAsync({ type: 'uint8array' }),
			),
		).rejects.toThrow('slide size');
	});
});

describe('rescaleSlideParts', () => {
	it('moves the frame of a group and leaves its inner coordinates', async () => {
		const inner =
			'<p:sp><p:spPr><a:xfrm><a:off x="5" y="6"/><a:ext cx="70" cy="80"/></a:xfrm><a:ln w="12700"/></p:spPr></p:sp>';
		const xml = await fitted(
			'p:sld',
			tree(
				`<p:grpSp><p:grpSpPr><a:xfrm>${FRAME}<a:chOff x="1" y="2"/><a:chExt cx="300" cy="400"/></a:xfrm></p:grpSpPr>${inner}</p:grpSp>`,
			),
		);
		expect(xml).toContain(`${FITTED}<a:chOff x="1" y="2"/><a:chExt cx="300" cy="400"/>`);
		expect(xml).toContain(inner.replace('12700', '9525'));
	});

	it('moves connectors, pictures, OLE previews and both branches of alternate content', async () => {
		const picture = `<p:pic><p:spPr><a:xfrm>${FRAME}</a:xfrm></p:spPr></p:pic>`;
		const xml = await fitted(
			'p:sld',
			tree(
				`<p:cxnSp><p:spPr><a:xfrm>${FRAME}</a:xfrm></p:spPr></p:cxnSp>${picture}` +
					`<mc:AlternateContent><mc:Choice Requires="x">${picture}</mc:Choice><mc:Fallback>${picture}</mc:Fallback></mc:AlternateContent>` +
					`<p:graphicFrame><p:xfrm>${FRAME}</p:xfrm><a:graphic><a:graphicData><p:oleObj>${picture}</p:oleObj></a:graphicData></a:graphic></p:graphicFrame>`,
			),
		);
		expect(xml.split(FITTED)).toHaveLength(7);
		expect(xml).not.toContain(FRAME);
	});

	it('scales text, tables and lines, and writes out the sizes Office assumes', async () => {
		const xml = await fitted(
			'p:sld',
			tree(
				'<p:sp><p:nvSpPr><p:nvPr/></p:nvSpPr><p:txBody><a:bodyPr lIns="0"/><a:p><a:pPr marL="400" indent="-400"><a:spcBef><a:spcPts val="600"/></a:spcBef><a:lnSpc><a:spcPct val="90000"/></a:lnSpc></a:pPr><a:r><a:rPr sz="2000"/><a:t>a</a:t></a:r><a:r><a:t>b</a:t></a:r></a:p></p:txBody></p:sp>' +
					'<p:sp><p:nvSpPr><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>c</a:t></a:r></a:p></p:txBody></p:sp>' +
					'<p:graphicFrame><a:graphic><a:graphicData><a:tbl><a:tblGrid><a:gridCol w="1000"/></a:tblGrid><a:tr h="400"><a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>',
			),
		);
		expect(xml).toContain('<a:bodyPr lIns="0" tIns="34290" rIns="68580" bIns="34290"/>');
		expect(xml).toContain('marL="300" indent="-300"');
		expect(xml).toContain('<a:spcPts val="450"/>');
		expect(xml).toContain('<a:spcPct val="90000"/>');
		expect(xml).toContain('<a:rPr sz="1500"/><a:t>a</a:t>');
		expect(xml).toContain('<a:rPr sz="1350"/><a:t>b</a:t>');
		// A placeholder keeps taking its size and insets from its layout.
		expect(xml).toContain('<a:bodyPr/><a:p><a:r><a:t>c</a:t>');
		expect(xml).toContain('<a:gridCol w="750"/>');
		expect(xml).toContain('<a:tr h="300">');
		expect(xml).toContain('<a:endParaRPr sz="1350"/>');
		expect(xml).toContain('<a:tcPr marL="68580" marR="68580" marT="34290" marB="34290"/>');
	});

	it('scales a motion path by what the slide lost on each side', async () => {
		const xml = await fitted(
			'p:sld',
			`${tree('')}<p:timing><p:animMotion path="M 0 0 L 0.25 0.4 C .1,.2 -0.5 1e-1 0 0 Z E"><p:by x="50000" y="20000"/></p:animMotion></p:timing>`,
		);
		expect(xml).toContain('path="M 0 0 L 0.25 0.3 C 0.1,0.15 -0.5 0.075 0 0 Z E"');
		expect(xml).toContain('<p:by x="50000" y="15000"/>');
	});

	it('scales SmartArt drawings and chart text without moving them', async () => {
		const drawing = await fitted(
			'dsp:drawing',
			`<dsp:spTree><dsp:sp><dsp:spPr><a:xfrm>${FRAME}</a:xfrm></dsp:spPr><dsp:txXfrm>${FRAME}</dsp:txXfrm></dsp:sp></dsp:spTree>`,
		);
		expect(drawing.split('<a:off x="750000" y="1500000"/>')).toHaveLength(3);
		expect(await fitted('c:chartSpace', '<a:defRPr sz="1200"/>')).toContain('sz="900"');
	});

	it('only moves objects when the content keeps its size', async () => {
		const xml = await fitted(
			'p:sldLayout',
			tree(
				`<p:sp><p:spPr><a:xfrm>${FRAME}</a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>a</a:t></a:r></a:p></p:txBody></p:sp>`,
			),
			STANDARD,
			WIDE,
		);
		expect(xml).toContain('<a:off x="2524000" y="2000000"/><a:ext cx="4000000" cy="800000"/>');
		expect(xml).toContain('<a:bodyPr/><a:p><a:r><a:t>a</a:t>');
	});
});
