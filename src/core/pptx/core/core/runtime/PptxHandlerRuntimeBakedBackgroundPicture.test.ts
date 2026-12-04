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

const SLIDE = 'ppt/slides/slide1.xml';
const MASTER = 'ppt/slideMasters/slideMaster1.xml';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const IMAGE_REL = `${R_NS}/image`;
/** A black pixel and a white one. */
const PICTURE = encodePng(2, 1, new Uint8Array([0, 0, 0, 255, 255, 255]));

/** A slide's own picture background under a duotone (black to 336699, white to FFCC00). */
const SLIDE_BACKGROUND = `<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip xmlns:r="${R_NS}" r:embed="rIdOwnBg"><a:alphaModFix amt="60000"/><a:duotone><a:srgbClr val="336699"/><a:srgbClr val="FFCC00"/></a:duotone></a:blip><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>`;
/** A master's own picture background in grey scale, over a picture of red and blue. */
const MASTER_BACKGROUND = `<p:bg><p:bgPr><a:blipFill><a:blip xmlns:r="${R_NS}" r:embed="rIdOwnBg"><a:grayscl/></a:blip><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>`;
const MASTER_PICTURE = encodePng(2, 1, new Uint8Array([255, 0, 0, 0, 0, 255]));

function withBackground(xml: string, background: string): string {
	return /<p:bg>[\s\S]*?<\/p:bg>/u.test(xml)
		? xml.replace(/<p:bg>[\s\S]*?<\/p:bg>/u, background)
		: xml.replace(/<p:cSld([^>]*)>/u, `<p:cSld$1>${background}`);
}

async function addRelationship(zip: JSZip, part: string, media: string): Promise<void> {
	const slash = part.lastIndexOf('/');
	const relsPath = `${part.slice(0, slash)}/_rels/${part.slice(slash + 1)}.rels`;
	const rels = await zip.file(relsPath)!.async('string');
	zip.file(
		relsPath,
		rels.replace(
			'</Relationships>',
			`<Relationship Id="rIdOwnBg" Type="${IMAGE_REL}" Target="../media/${media}"/></Relationships>`,
		),
	);
}

/**
 * A generated deck of two slides over a master with a grey-scale picture background; the first
 * slide has its own duotone picture background, the second inherits the master's.
 */
async function deck(slidePicture: Uint8Array = PICTURE): Promise<ArrayBuffer> {
	const seed = await PresentationBuilder.create();
	seed.data.slides.push(seed.createSlide('Blank').build(), seed.createSlide('Blank').build());
	const zip = await JSZip.loadAsync(await seed.handler.save(seed.data.slides));
	zip.file('ppt/media/slide-bg.png', slidePicture);
	zip.file('ppt/media/master-bg.png', MASTER_PICTURE);
	const types = await zip.file('[Content_Types].xml')!.async('string');
	if (!types.includes('Extension="png"')) {
		zip.file(
			'[Content_Types].xml',
			types.replace('<Default ', '<Default Extension="png" ContentType="image/png"/><Default '),
		);
	}
	zip.file(SLIDE, withBackground(await zip.file(SLIDE)!.async('string'), SLIDE_BACKGROUND));
	await addRelationship(zip, SLIDE, 'slide-bg.png');
	zip.file(MASTER, withBackground(await zip.file(MASTER)!.async('string'), MASTER_BACKGROUND));
	await addRelationship(zip, MASTER, 'master-bg.png');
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

/** A part's `p:bg`, empty elements written self-closing as the writer may expand them. */
function ownBackground(xml: string): string | undefined {
	return /<p:bg>[\s\S]*?<\/p:bg>/u.exec(xml)?.[0].replace(/<([\w:]+)([^<>]*)><\/\1>/gu, '<$1$2/>');
}

function media(zip: JSZip): string[] {
	return zip
		.file(/^ppt\/media\//u)
		.map((file) => file.name)
		.sort();
}

describe("a part's own background picture with colour effects", () => {
	const handlers: PptxHandler[] = [];
	afterEach(() => {
		for (const handler of handlers.splice(0)) handler.dispose();
	});
	async function load(slidePicture?: Uint8Array) {
		const handler = new PptxHandler();
		handlers.push(handler);
		const source = await deck(slidePicture);
		return { handler, source, data: await handler.load(source) };
	}

	it('paints the slide picture recoloured, leaving only its transparency to the renderer', async () => {
		const { data } = await load();
		const slide = data.slides[0]!;
		expect(await pixels(slide.backgroundImage)).toEqual([
			[0x33, 0x66, 0x99],
			[0xff, 0xcc, 0x00],
		]);
		expect(slide.backgroundImageProperties?.imageEffects).toEqual({
			alphaModFix: 60,
			alphaModFixRawXml: expect.anything(),
		});
	});

	it('paints the master picture recoloured, for the master and the slides that inherit it', async () => {
		const { data } = await load();
		const grey = await pixels(data.slideMasters?.[0]?.backgroundImage);
		expect(grey).toHaveLength(2);
		for (const pixel of grey) {
			expect(new Set(pixel).size).toBe(1);
		}
		const inheriting = data.slides[1]!;
		expect(await pixels(inheriting.backgroundImage)).toEqual(grey);
		expect(inheriting.backgroundImageProperties?.imageEffects).toBeUndefined();
	});

	it('keeps the effects for the renderer when the picture cannot be decoded', async () => {
		const { data } = await load(new Uint8Array([1, 2, 3, 4]));
		const effects = data.slides[0]!.backgroundImageProperties?.imageEffects;
		expect(effects?.duotone).toMatchObject({ color1: '#336699', color2: '#FFCC00' });
		expect(effects?.alphaModFix).toBe(60);
	});

	it('prints the recoloured picture to PDF', async () => {
		const { data } = await load();
		const { bytes, report } = await exportPptxPdf(data, { slides: [0] });
		expect(report.omitted).toEqual([]);
		const page = await (await openPdf(bytes)).page(0, { images: true });
		expect(page.images).toHaveLength(1);
		const raster = decodePng(page.images[0]!.data!);
		expect([...raster!.rgb.subarray(0, 6)]).toEqual([0x33, 0x66, 0x99, 0xff, 0xcc, 0x00]);
	});

	async function savedParts(handler: PptxHandler, data: Awaited<ReturnType<PptxHandler['load']>>) {
		const saved = await JSZip.loadAsync(
			await handler.save(data.slides, { slideMasters: data.slideMasters }),
		);
		return {
			saved,
			slide: await saved.file(SLIDE)!.async('string'),
			master: await saved.file(MASTER)!.async('string'),
			slideRels: await saved.file('ppt/slides/_rels/slide1.xml.rels')!.async('string'),
		};
	}

	it('saves the original pictures and effects of an unedited deck', async () => {
		const { handler, source, data } = await load();
		const original = await JSZip.loadAsync(source);
		const { saved, slide, master, slideRels } = await savedParts(handler, data);
		expect(ownBackground(slide)).toBe(ownBackground(await original.file(SLIDE)!.async('string')));
		expect(ownBackground(master)).toBe(ownBackground(await original.file(MASTER)!.async('string')));
		expect(slideRels).toContain('Id="rIdOwnBg"');
		expect(slideRels).toContain('Target="../media/slide-bg.png"');
		expect(await saved.file('ppt/media/slide-bg.png')!.async('uint8array')).toEqual(PICTURE);
		// No recoloured copy is written next to it.
		expect(media(saved)).toEqual(media(original));
	});

	it('saves the original picture and effects after an edit to another property', async () => {
		const { handler, source, data } = await load();
		const original = await JSZip.loadAsync(source);
		const slides = data.slides.map((slide, index) =>
			index === 0 ? { ...slide, backgroundColor: '#FF0000', hidden: true } : slide,
		);
		const { slide } = await savedParts(handler, { ...data, slides });
		expect(slide).toContain('show="0"');
		expect(ownBackground(slide)).toBe(ownBackground(await original.file(SLIDE)!.async('string')));
	});
});
