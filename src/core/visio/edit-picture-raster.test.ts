import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { decodePng } from '../drawingml/raster-decode';
import { encodePng } from '../drawingml/raster-encode';
import { encodeJpeg } from '../drawingml/raster-resample';
import { createVsdx } from './create-document';
import { editVsdx } from './edit';
import { parseVsdx } from './parser';
import { tiffPicture } from './picture-test-fixtures';
import { visioPictureTone } from './ui/picture-tone';
import { copySnapshotScene } from './ui/snapshot-scene';

const target = { pageId: '0', shapeId: '1' };
const compress = { type: 'compress-picture', ...target, targetPpi: 96 } as const;
const balance = { type: 'auto-balance-picture', ...target } as const;
const pixels = Uint8Array.from(
	{ length: 384 * 192 * 3 },
	(_, i) => 32 + ((i * 7919 + (i >> 4)) % 96),
);
const png = () =>
	encodePng(
		384,
		192,
		pixels,
		Uint8Array.from({ length: 384 * 192 }, (_, i) => (i % 384 < 192 ? 128 : 255)),
	);
async function insert(image: Uint8Array) {
	return (
		await editVsdx(await createVsdx(), [
			{ type: 'insert-picture', ...target, x: 3, y: 2, width: 2, height: 1, image },
		])
	).bytes;
}
async function shape(bytes: Uint8Array) {
	return (await parseVsdx(bytes)).pages[0]!.shapes[0]!;
}

it.each(['png', 'jpeg'])(
	'compresses only the %s part, retaining the crop, style and image format',
	async (format) => {
		const image = format === 'png' ? png() : await encodeJpeg(384, 192, pixels, 0.97);
		const cropped = await editVsdx(await insert(image), [
			{ type: 'crop-picture', ...target, crop: 'square' },
			{ type: 'set-picture-adjust', ...target, brightness: 0.7 },
		]);
		const result = await editVsdx(cropped.bytes, [compress]);
		expect(result.changedParts).toEqual([`visio/media/image1.${format}`]);
		const saved = (await shape(result.bytes)).image!;
		expect(saved).toMatchObject({
			mimeType: `image/${format}`,
			pixelWidth: 192,
			pixelHeight: 96,
			x: -0.5,
			width: 2,
			height: 1,
			brightness: 0.7,
		});
		expect(saved.bytes.length).toBeLessThan(image.length);
		if (format === 'png') {
			const alpha = decodePng(saved.bytes)!.alpha!;
			expect(alpha[0]).toBe(128);
			expect(alpha[191]).toBe(255);
		}
		const restored = await editVsdx(result.bytes, [
			{ type: 'crop-picture', ...target, crop: 'reset' },
		]);
		expect((await shape(restored.bytes)).width).toBe(2);
	},
);

it('uses physical inches on a scaled page and can balance the compressed JPEG in the same edit', async () => {
	const original = await insert(await encodeJpeg(384, 192, pixels, 0.98));
	const scaled = await editVsdx(original, [
		{ type: 'set-page-setup', pageId: '0', scale: { page: 1, drawing: 2, unit: 'FT' } },
	]);
	const result = await editVsdx(scaled.bytes, [compress, balance]);
	expect((await shape(result.bytes)).image).toMatchObject({
		pixelWidth: 96,
		pixelHeight: 48,
		contrast: 0.75,
	});
	expect([...result.changedParts].sort()).toEqual([
		'visio/media/image1.jpeg',
		'visio/pages/page1.xml',
	]);
});

it('balances only the visible opaque pixels and saves editable adjustments without changing the image', async () => {
	// The crop shows columns 2..5. Black and white inside that range have zero opacity.
	const row = [0, 0, 0, 64, 128, 255, 255, 255];
	const rgb = Uint8Array.from(row.flatMap((v) => [v, v, v]));
	const image = encodePng(8, 1, rgb, Uint8Array.of(255, 255, 0, 255, 255, 0, 255, 255));
	const result = await editVsdx(await insert(image), [
		{ type: 'crop-picture', ...target, crop: 'square' },
		balance,
	]);
	expect(result.changedParts).toEqual(['visio/pages/page1.xml']);
	const saved = (await shape(result.bytes)).image!;
	expect(saved.contrast).toBe(0.75);
	// The middle of 64 to 128 is painted mid grey, and the range twice as wide.
	const { slope, intercept } = visioPictureTone(saved)!;
	expect(slope * 64 + intercept * 255).toBeCloseTo(63.5, 0);
	expect(slope * 128 + intercept * 255).toBeCloseTo(191.5, 0);
	expect(saved.bytes).toEqual(image);
	expect(copySnapshotScene(await parseVsdx(result.bytes)).pages[0]!.shapes[0]!.image).toEqual(
		saved,
	);
	const reset = await editVsdx(result.bytes, [
		{ type: 'set-picture-adjust', ...target, brightness: 0.5, contrast: 0.5 },
	]);
	expect((await shape(reset.bytes)).image!.contrast).toBeUndefined();
});

async function sharedPicture(image: Uint8Array, separateIds: boolean) {
	const zip = await JSZip.loadAsync(await insert(image));
	const path = 'visio/pages/page1.xml';
	const xml = await zip.file(path)!.async('string');
	const shape = xml.match(/<Shape ID="1"[\s\S]*?<\/Shape>/)![0];
	const id = shape.match(/r:id="([^"]+)"/)![1]!;
	let second = shape.replace('ID="1"', 'ID="2"');
	if (separateIds) {
		const relsPath = 'visio/pages/_rels/page1.xml.rels';
		const rels = await zip.file(relsPath)!.async('string');
		const link = rels.match(/<Relationship [^>]*Target="..\/media\/image1.png"[^>]*\/>/)![0];
		zip.file(
			relsPath,
			rels.replace(
				'</Relationships>',
				link.replace(`Id="${id}"`, 'Id="rIdShared"') + '</Relationships>',
			),
		);
		second = second.replace(`r:id="${id}"`, 'r:id="rIdShared"');
	}
	zip.file(path, xml.replace(shape, shape + second));
	return zip.generateAsync({ type: 'uint8array' });
}

it.each([false, true])(
	'compresses only one use of shared media (separate IDs: %s)',
	async (separateIds) => {
		const image = png();
		const result = await editVsdx(await sharedPicture(image, separateIds), [compress, balance]);
		const saved = await JSZip.loadAsync(result.bytes);
		expect(await saved.file('visio/media/image1.png')!.async('uint8array')).toEqual(image);
		expect([...result.changedParts].sort()).toEqual([
			'[Content_Types].xml',
			'visio/media/image2.png',
			'visio/pages/_rels/page1.xml.rels',
			'visio/pages/page1.xml',
		]);
		const [first, second] = (await parseVsdx(result.bytes)).pages[0]!.shapes;
		expect(first?.image).toMatchObject({ contrast: 0.75, pixelWidth: 192, pixelHeight: 96 });
		expect(second?.image).toMatchObject({ pixelWidth: 384, pixelHeight: 192 });
		expect(second?.image?.bytes).toEqual(image);
		expect(second?.image?.contrast).toBeUndefined();
		expect(first!.image!.bytes.length).toBeLessThan(image.length);
	},
);

it('preserves new picture and swimlane relationships in a single transaction', async () => {
	const image = png();
	const result = await editVsdx(await sharedPicture(image, false), [
		compress,
		{
			type: 'create-swimlanes',
			pageId: '0',
			frameId: '50',
			laneIds: ['51', '52'],
			headings: ['A', 'B'],
			box: { x: 5, y: 5, width: 7, height: 4 },
			direction: 'horizontal',
			title: 'Flow',
			listId: '54',
			phaseListId: '55',
		},
	]);
	const shapes = (await parseVsdx(result.bytes)).pages[0]!.shapes;
	expect(shapes.find((shape) => shape.id === '1')?.image?.pixelWidth).toBe(192);
	expect(shapes.find((shape) => shape.id === '2')?.image?.bytes).toEqual(image);
	expect(shapes.find((shape) => shape.id === '50')?.structure).toMatchObject({
		type: 'container',
		swimlane: { role: 'frame' },
	});
});

it('does not create a private copy if the shared image would not get smaller', async () => {
	const image = encodePng(1, 1, Uint8Array.of(1, 2, 3));
	const bytes = await sharedPicture(image, false);
	const snapshot = bytes.slice();
	await expect(editVsdx(bytes, [compress])).rejects.toMatchObject({ code: 'PICTURE_NOT_SMALLER' });
	expect(bytes).toEqual(snapshot);
});

it('refuses invalid resolution, larger output and empty histograms', async () => {
	const bytes = await insert(encodePng(1, 1, Uint8Array.of(1, 2, 3), Uint8Array.of(0)));
	await expect(editVsdx(bytes, [{ ...compress, targetPpi: NaN }])).rejects.toMatchObject({
		code: 'INVALID_EDIT',
	});
	await expect(editVsdx(bytes, [compress])).rejects.toMatchObject({ code: 'PICTURE_NOT_SMALLER' });
	await expect(editVsdx(bytes, [balance])).rejects.toMatchObject({ code: 'PICTURE_BALANCED' });
});

/** A GIF of grey noise, one index a pixel; index 0 is transparent. */
function gif(width: number, height: number, frames = 1): Uint8Array {
	const size = [width & 255, width >> 8, height & 255, height >> 8];
	const codes: number[] = [];
	for (let i = 0; i < width * height; i++) {
		// A clear code in time keeps every code at nine bits.
		if (i % 200 === 0) codes.push(256);
		codes.push(i % width === 0 ? 0 : 32 + ((i * 7919 + (i >> 4)) % 96));
	}
	codes.push(257);
	const data = new Uint8Array(Math.ceil((codes.length * 9) / 8));
	codes.forEach((code, index) => {
		const bit = index * 9;
		data[bit >> 3]! |= (code << (bit & 7)) & 255;
		data[(bit >> 3) + 1]! |= code >> (8 - (bit & 7));
	});
	const blocks: number[] = [];
	for (let at = 0; at < data.length; at += 255) {
		const block = data.subarray(at, at + 255);
		blocks.push(block.length, ...block);
	}
	const frame = [0x21, 0xf9, 4, 1, 0, 0, 0, 0, 0x2c, 0, 0, 0, 0, ...size, 0, 8, ...blocks, 0];
	return Uint8Array.from([
		...new TextEncoder().encode('GIF89a'),
		...size,
		0xf7,
		0,
		0,
		...Array.from({ length: 256 }, (_, grey) => [grey, grey, grey]).flat(),
		...Array.from({ length: frames }, () => frame).flat(),
		0x3b,
	]);
}
/** The fixture's uncompressed TIFF, grown to this size. */
function tiff(width: number, height: number): Uint8Array {
	const samples = pixels.subarray(0, width * height * 3);
	const bytes = new Uint8Array(128 + samples.length);
	bytes.set(tiffPicture());
	const view = new DataView(bytes.buffer);
	for (const [tag, value] of [
		[0, width],
		[1, height],
		[7, height],
		[8, samples.length],
	] as const)
		view[tag === 8 ? 'setUint32' : 'setUint16'](18 + tag * 12, value, true);
	bytes.set(samples, 128);
	return bytes;
}

it.each([
	['gif', gif(384, 192)],
	['tiff', tiff(384, 192)],
] as const)('saves a compressed %s as PNG and removes the original', async (format, image) => {
	const bytes = await insert(image);
	const result = await editVsdx(bytes, [compress]);
	const zip = await JSZip.loadAsync(result.bytes);
	expect(Object.keys(zip.files).filter((name) => name.startsWith('visio/media/image'))).toEqual([
		'visio/media/image2.png',
	]);
	expect(await zip.file('visio/pages/_rels/page1.xml.rels')!.async('string')).not.toContain(
		`.${format}"`,
	);
	expect(await zip.file('visio/pages/page1.xml')!.async('string')).toContain(
		'CompressionType="PNG"',
	);
	const saved = (await shape(result.bytes)).image!;
	expect(saved).toMatchObject({ mimeType: 'image/png', pixelWidth: 192, pixelHeight: 96 });
	expect(saved.sourceMimeType).toBeUndefined();
	expect(!!decodePng(saved.bytes)!.alpha).toBe(format === 'gif');
	const both = await editVsdx(bytes, [compress, balance]);
	expect((await shape(both.bytes)).image).toMatchObject({ mimeType: 'image/png', contrast: 0.75 });
	// Auto Balance reads the picture and leaves it as it is.
	const balanced = await editVsdx(bytes, [balance]);
	expect(balanced.changedParts).toEqual(['visio/pages/page1.xml']);
	expect((await shape(balanced.bytes)).image!.brightness).toBeGreaterThan(0.5);
});

it('keeps a GIF another shape uses, and the frames of an animated one', async () => {
	const zip = await JSZip.loadAsync(await insert(gif(384, 192)));
	const path = 'visio/pages/page1.xml';
	const xml = await zip.file(path)!.async('string');
	const one = xml.match(/<Shape ID="1"[\s\S]*?<\/Shape>/)![0];
	zip.file(path, xml.replace(one, one + one.replace('ID="1"', 'ID="2"')));
	const result = await editVsdx(await zip.generateAsync({ type: 'uint8array' }), [compress]);
	const [first, second] = (await parseVsdx(result.bytes)).pages[0]!.shapes;
	expect(first!.image!.mimeType).toBe('image/png');
	expect(second!.image!.bytes).toEqual(gif(384, 192));

	const animated = await insert(gif(384, 192, 2));
	await expect(editVsdx(animated, [compress])).rejects.toThrow(/animated GIF/);
	expect((await editVsdx(animated, [balance])).changedParts).toEqual(['visio/pages/page1.xml']);
});
