import { resolveObjectURL } from 'node:buffer';

import JSZip from 'jszip';
import { afterEach, describe, expect, it } from 'vitest';

import { decodeBase64 } from '../../../../digest/base64';
import { decodePng } from '../../../../drawingml/raster-decode';
import { encodePng } from '../../../../drawingml/raster-encode';
import { openPdf } from '../../../../pdf';
import { exportPptxPdf } from '../../../pdf-export';
import { PresentationBuilder } from '../../builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../PptxHandler';

const MASTER = 'ppt/slideMasters/slideMaster1.xml';
const THEME = 'ppt/theme/theme1.xml';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const IMAGE_REL = `${R_NS}/image`;

/** The third background fill style of many built-in themes: a picture recoloured by `phClr`. */
const PICTURE_STYLE = `<a:blipFill rotWithShape="1"><a:blip xmlns:r="${R_NS}" r:embed="rIdBg"><a:duotone><a:schemeClr val="phClr"/><a:schemeClr val="phClr"><a:tint val="50000"/></a:schemeClr></a:duotone></a:blip><a:stretch/></a:blipFill>`;

/**
 * A generated deck whose master background is `<p:bgRef idx="1003">` with a colour of `phClr`,
 * the theme's third background fill style being a black and white picture under a duotone.
 */
async function deckWithThemePictureBackground(bgRefColor: string): Promise<ArrayBuffer> {
	const seed = await PresentationBuilder.create();
	seed.data.slides.push(seed.createSlide('Blank').build());
	const zip = await JSZip.loadAsync(await seed.handler.save(seed.data.slides));
	const theme = await zip.file(THEME)!.async('string');
	const styles = `<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>${PICTURE_STYLE}</a:bgFillStyleLst>`;
	expect(theme).toMatch(/<a:bgFillStyleLst>[\s\S]*?<\/a:bgFillStyleLst>/u);
	zip.file(THEME, theme.replace(/<a:bgFillStyleLst>[\s\S]*?<\/a:bgFillStyleLst>/u, styles));
	zip.file(
		'ppt/theme/_rels/theme1.xml.rels',
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdBg" Type="${IMAGE_REL}" Target="../media/theme-bg.png"/></Relationships>`,
	);
	zip.file('ppt/media/theme-bg.png', encodePng(2, 1, new Uint8Array([0, 0, 0, 255, 255, 255])));
	const types = await zip.file('[Content_Types].xml')!.async('string');
	if (!types.includes('Extension="png"')) {
		zip.file(
			'[Content_Types].xml',
			types.replace('<Default ', '<Default Extension="png" ContentType="image/png"/><Default '),
		);
	}
	const master = await zip.file(MASTER)!.async('string');
	const background = `<p:bg><p:bgRef idx="1003"><a:srgbClr val="${bgRefColor}"/></p:bgRef></p:bg>`;
	zip.file(
		MASTER,
		/<p:bg>[\s\S]*?<\/p:bg>/u.test(master)
			? master.replace(/<p:bg>[\s\S]*?<\/p:bg>/u, background)
			: master.replace(/<p:cSld([^>]*)>/u, `<p:cSld$1>${background}`),
	);
	const bytes = await zip.generateAsync({ type: 'uint8array' });
	return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}

async function pictureBytes(url: string): Promise<Uint8Array> {
	if (url.startsWith('data:')) {
		return decodeBase64(url.slice(url.indexOf(',') + 1))!;
	}
	const blob = resolveObjectURL(url);
	expect(blob, `unresolvable picture URL ${url}`).toBeTruthy();
	return new Uint8Array(await blob!.arrayBuffer());
}

async function pixels(url: string | undefined): Promise<number[][]> {
	expect(url).toBeTruthy();
	const raster = decodePng(await pictureBytes(url!));
	expect(raster).toBeTruthy();
	const { width, height, rgb } = raster!;
	return Array.from({ length: width * height }, (_, pixel) => [
		...rgb.subarray(pixel * 3, pixel * 3 + 3),
	]);
}

describe('a theme background picture reached through p:bgRef (issue #735)', () => {
	const handlers: PptxHandler[] = [];
	afterEach(() => {
		for (const handler of handlers.splice(0)) handler.dispose();
	});
	async function load(bgRefColor: string) {
		const handler = new PptxHandler();
		handlers.push(handler);
		return { handler, data: await handler.load(await deckWithThemePictureBackground(bgRefColor)) };
	}

	it('paints the theme picture recoloured by its duotone, phClr being the bgRef colour', async () => {
		const { data } = await load('336699');
		const slide = data.slides[0]!;

		const [dark, light] = await pixels(slide.backgroundImage);
		// Black maps to the first duotone colour, phClr itself.
		expect(dark).toEqual([0x33, 0x66, 0x99]);
		// White maps to the second, phClr tinted halfway towards white.
		expect(light!.every((channel, index) => channel > dark![index]! && channel < 255)).toBe(true);
		// The recolouring is in the pixels; no renderer applies it a second time.
		expect(slide.backgroundImageProperties?.imageEffects?.duotone).toBeUndefined();

		// The master shows the same picture, and a slide that follows it inherits it.
		const master = data.slideMasters?.[0];
		expect(await pixels(master?.backgroundImage)).toEqual([dark, light]);
	});

	it('recolours by the colour of each bgRef', async () => {
		const { data } = await load('CC3300');
		const [dark] = await pixels(data.slides[0]!.backgroundImage);
		expect(dark).toEqual([0xcc, 0x33, 0x00]);
	});

	it('prints the same recoloured picture to PDF', async () => {
		const { data } = await load('336699');
		const { bytes, report } = await exportPptxPdf(data);
		expect(report.omitted).toEqual([]);
		const page = await (await openPdf(bytes)).page(0, { images: true });
		expect(page.images).toHaveLength(1);
		const image = page.images[0]!;
		expect(image).toMatchObject({ x: 0, y: 0, format: 'png' });
		const raster = decodePng(image.data!);
		expect([...raster!.rgb.subarray(0, 3)]).toEqual([0x33, 0x66, 0x99]);
	});

	it('keeps the theme reference on save', async () => {
		const { handler, data } = await load('336699');
		const saved = await JSZip.loadAsync(
			await handler.save(data.slides, { slideMasters: data.slideMasters }),
		);
		const master = await saved.file(MASTER)!.async('string');
		expect(master).toContain('<p:bgRef idx="1003">');
		const slide = await saved.file('ppt/slides/slide1.xml')!.async('string');
		expect(slide).not.toContain('<p:bg>');
	});
});
