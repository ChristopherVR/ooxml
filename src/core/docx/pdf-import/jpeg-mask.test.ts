import { unzipSync } from 'fflate';
import { encode as encodeJpeg } from 'jpeg-js';
import { describe, expect, it } from 'vitest';
import { decodePng } from '../../drawingml/raster-decode';
import { simplePdf, stream } from '../../pdf/test-support/build';
import { convertPdf } from './index';

describe('convertPdf with a masked JPEG (#1099)', () => {
	it('writes a black JPEG with a disc soft mask as a PNG whose alpha is the disc', async () => {
		const size = 64;
		const jpeg = new Uint8Array(
			encodeJpeg(
				{
					data: new Uint8Array(size * size * 4)
						.fill(255)
						.map((value, index) => (index % 4 === 3 ? value : 0)),
					width: size,
					height: size,
				},
				90,
			).data,
		);
		const mask = new Uint8Array(size * size);
		for (let y = 0; y < size; y++)
			for (let x = 0; x < size; x++)
				mask[y * size + x] = (x - 32) ** 2 + (y - 32) ** 2 < 26 ** 2 ? 255 : 0;
		const pdf = simplePdf(
			'BT /F1 14 Tf 72 760 Td (Text under the picture.) Tj ET q 150 0 0 150 72 580 cm /Im1 Do Q',
			{
				resources: '/XObject << /Im1 6 0 R >>',
				objects: [
					stream(
						`/Type /XObject /Subtype /Image /Width ${size} /Height ${size} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /SMask 7 0 R`,
						jpeg,
						true,
					),
					stream(
						`/Type /XObject /Subtype /Image /Width ${size} /Height ${size} /ColorSpace /DeviceGray /BitsPerComponent 8`,
						mask,
					),
				],
			},
		);
		const { docx } = await convertPdf(pdf);
		const media = Object.entries(unzipSync(docx)).filter(
			([name]) => name.startsWith('word/media/') && !name.endsWith('/'),
		);
		expect(media.map(([name]) => name.replace(/\d+/, 'N'))).toEqual(['word/media/pdf-imageN.png']);
		const { alpha } = decodePng(media[0]![1])!;
		expect([...alpha!]).toEqual([...mask]);
	});
});
