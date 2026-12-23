import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { describe, expect, it, vi } from 'vitest';
import { encodeBase64 } from '../../digest/base64';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from '../../drawingml/raster-image';
import { PptxHandler } from '../core';
import { parseDataUrlToBytes } from '../core/utils/data-url-utils';
import { exportDeckSvg } from './deck-svg';
import { deckPictureInliner } from './deck-svg-pictures';

const FIXTURE = new URL('../__tests__/fixtures/picture-formats.pptx', import.meta.url);
const NOT_CONVERTED =
	'A picture in a format browsers do not draw could not be converted and was left out.';

async function part(extension: string): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(await readFile(FIXTURE));
	return zip.file(new RegExp(`^ppt/media/.*\\.${extension}$`, 'u'))[0]!.async('uint8array');
}
const url = (type: string, bytes: Uint8Array) => `data:image/${type};base64,${encodeBase64(bytes)}`;

describe('pictures of the headless SVG export', () => {
	it('draws the TIFF, EMF and WMF pictures of a deck as PNG', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(new Uint8Array(await readFile(FIXTURE)).buffer, {
			eagerDecodeImages: true,
		});
		const pictures = data.slides[0]!.elements.filter(
			(element) =>
				element.type === 'picture' && /\.(?:tif|emf|wmf)$/u.test(element.imagePath ?? ''),
		);
		expect(pictures).toHaveLength(3);
		const { svgs, warnings } = await exportDeckSvg({
			...data,
			slides: [{ ...data.slides[0]!, elements: pictures }],
		});
		handler.dispose();
		expect(warnings).toEqual([]);
		expect(svgs[0]!.match(/<image\b[^>]*href="data:image\/png;base64,/gu)).toHaveLength(3);
	});

	it.each(['tif', 'emf', 'wmf'])('converts %s data once', async (extension) => {
		const dropped = vi.fn();
		const inline = deckPictureInliner(dropped);
		const source = url(extension === 'tif' ? 'tiff' : `x-${extension}`, await part(extension));
		const [first, second] = await Promise.all([inline(source), inline(source)]);
		expect(second).toBe(first);
		const { mimeType, pixelWidth } = inspectRasterImageStructure(
			parseDataUrlToBytes(first!)!.bytes,
			RASTER_IMAGE_LIMITS,
		);
		expect(mimeType).toBe('image/png');
		expect(pixelWidth).toBeGreaterThan(0);
		expect(dropped).not.toHaveBeenCalled();
	});

	it('leaves out damaged data and formats without a decoder, with a warning', async () => {
		const tiff = await part('tif');
		for (const source of [
			url('tiff', tiff.subarray(0, 40)),
			url('tiff', Uint8Array.of(1, 2, 3)),
			url('x-emf', Uint8Array.of(1, 0, 0, 0)),
			url('vnd.ms-photo', Uint8Array.of(0x49, 0x49, 0xbc, 1)),
			'data:image/tiff,not-base64',
		]) {
			const dropped = vi.fn();
			expect(await deckPictureInliner(dropped)(source)).toBeUndefined();
			expect(dropped.mock.calls).toEqual([[NOT_CONVERTED]]);
		}
	});
});
