import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { createVsdx } from './create-document';
import { editVsdx } from './edit';
import { parseVsdx } from './parser';
import { bmpPicture } from './picture-test-fixtures';

/** An uncompressed 24-bit bitmap of `size` by `size` pixels, all one blue, as Visio stores icons. */
function largeBmp(size: number): Uint8Array<ArrayBuffer> {
	const row = Math.ceil((size * 3) / 4) * 4;
	const bytes = new Uint8Array(54 + row * size);
	const view = new DataView(bytes.buffer);
	view.setUint16(0, 0x424d);
	view.setUint32(2, bytes.length, true);
	view.setUint32(10, 54, true);
	view.setUint32(14, 40, true);
	view.setInt32(18, size, true);
	view.setInt32(22, size, true);
	view.setUint16(26, 1, true);
	view.setUint16(28, 24, true);
	view.setUint32(34, row * size, true);
	for (let y = 0; y < size; y++) for (let x = 0; x < size; x++) bytes[54 + y * row + x * 3] = 255;
	return bytes;
}

it('opens a drawing whose picture part is larger than 16 MiB, as Visio does', async () => {
	const { bytes } = await editVsdx(await createVsdx(), [
		{
			type: 'insert-picture',
			pageId: '0',
			shapeId: '1',
			x: 1,
			y: 2,
			width: 2,
			height: 2,
			image: bmpPicture(),
		},
	]);
	const zip = await JSZip.loadAsync(bytes);
	const big = largeBmp(2400);
	expect(big.length).toBeGreaterThan(16 * 1024 * 1024);
	zip.file('visio/media/image1.bmp', big);
	const model = await parseVsdx(await zip.generateAsync({ type: 'uint8array' }));
	expect(model.pages[0]?.shapes[0]?.image).toMatchObject({
		sourceMimeType: 'image/bmp',
		pixelWidth: 2400,
		pixelHeight: 2400,
	});
}, 60_000);
