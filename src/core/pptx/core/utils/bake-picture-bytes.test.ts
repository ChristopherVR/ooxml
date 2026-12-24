import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { decodeInspectedPng } from '../../../drawingml/raster-decode';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from '../../../drawingml/raster-image';
import { encodeBase64 } from '../../../digest/base64';
import { PptxHandler } from '../PptxHandler';
import { bakePictureColorEffects } from './bake-picture-bytes';
import { parseDataUrlToBytes } from './data-url-utils';

const FIXTURE = new URL('../../__tests__/fixtures/picture-formats.pptx', import.meta.url);

async function part(extension: string): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(await readFile(FIXTURE));
	return zip.file(new RegExp(`^ppt/media/.*\\.${extension}$`, 'u'))[0]!.async('uint8array');
}
/** Two pixels, red and blue, as a 24-bit BMP. */
function bmp(): Uint8Array {
	const bytes = new Uint8Array(62);
	const view = new DataView(bytes.buffer);
	bytes.set([0x42, 0x4d]);
	view.setUint32(2, 62, true);
	view.setUint32(10, 54, true);
	view.setUint32(14, 40, true);
	view.setInt32(18, 2, true);
	view.setInt32(22, 1, true);
	view.setUint16(26, 1, true);
	view.setUint16(28, 24, true);
	bytes.set([0, 0, 255, 255, 0, 0], 54);
	return bytes;
}
const pixels = (png: Uint8Array) =>
	decodeInspectedPng(png, inspectRasterImageStructure(png, RASTER_IMAGE_LIMITS))!;
const isGray = ({ rgb }: { rgb: Uint8Array }) =>
	rgb.every((value, index) => value === rgb[index - (index % 3)]);

describe('bakePictureColorEffects', () => {
	it.each([
		['bmp', async () => bmp()],
		['gif', () => part('gif')],
		['tif', () => part('tif')],
	])('recolours a %s picture', async (_format, read) => {
		const baked = await bakePictureColorEffects(await read(), { grayscale: true });
		expect(isGray(pixels(baked!))).toBe(true);
	});

	it('keeps the colours apart by their brightness', async () => {
		const { width, height, rgb } = pixels(
			(await bakePictureColorEffects(bmp(), { grayscale: true }))!,
		);
		expect([width, height]).toEqual([2, 1]);
		expect(rgb[0]).toBeGreaterThan(rgb[3]!);
	});

	it('gives nothing for a damaged picture', async () => {
		for (const bytes of [bmp().subarray(0, 56), (await part('tif')).subarray(0, 40)])
			expect(await bakePictureColorEffects(bytes, { grayscale: true })).toBeUndefined();
	});
});

describe('a slide background in an older picture format', () => {
	async function deck(picture: Uint8Array) {
		const { handler, data, createSlide } = await PptxHandler.createBlank();
		data.slides = [createSlide('Blank').addText('Text').build()];
		const zip = await JSZip.loadAsync(await handler.save(data.slides));
		handler.dispose();
		const edit = async (path: string, from: string, to: string) => {
			const xml = await zip.file(path)!.async('string');
			expect(xml).toContain(from);
			zip.file(path, xml.replace(from, to));
		};
		await edit(
			'ppt/slides/slide1.xml',
			'<p:spTree>',
			'<p:bg><p:bgPr><a:blipFill><a:blip r:embed="rIdB"><a:grayscl/></a:blip><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg><p:spTree>',
		);
		await edit(
			'ppt/slides/_rels/slide1.xml.rels',
			'</Relationships>',
			'<Relationship Id="rIdB" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/back.bmp"/></Relationships>',
		);
		await edit(
			'[Content_Types].xml',
			'</Types>',
			'<Default Extension="bmp" ContentType="image/bmp"/></Types>',
		);
		zip.file('ppt/media/back.bmp', picture);
		return zip.generateAsync({ type: 'arraybuffer' });
	}

	it('is loaded recoloured and saved as it was', async () => {
		const handler = new PptxHandler();
		const { slides } = await handler.load(await deck(bmp()), { preferDataUrls: true });
		const { backgroundImage } = slides[0]!;
		expect(backgroundImage).toMatch(/^data:image\/png;/u);
		expect(isGray(pixels(parseDataUrlToBytes(backgroundImage!)!.bytes))).toBe(true);
		const saved = await JSZip.loadAsync(await handler.save(slides));
		handler.dispose();
		expect(await saved.file('ppt/media/back.bmp')!.async('uint8array')).toEqual(bmp());
		expect(await saved.file('ppt/slides/slide1.xml')!.async('string')).toContain('<a:grayscl');
	});

	it('is loaded as it is when it cannot be read', async () => {
		const damaged = bmp().slice(0, 56);
		const handler = new PptxHandler();
		const { slides } = await handler.load(await deck(damaged), { preferDataUrls: true });
		handler.dispose();
		expect(slides[0]!.backgroundImage).toBe(`data:image/bmp;base64,${encodeBase64(damaged)}`);
	});
});
