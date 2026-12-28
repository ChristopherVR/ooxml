import { readFileSync } from 'node:fs';
import { convertMetafileToSvgTree } from 'emf-converter';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { VisioMetafileTreeConverter } from './convert-metafile';
import { createVsdx } from './create-document';
import type { VisioShape } from './model';
import { parseVsdx } from './parser';
import { editVsdx, type VisioEdit } from './edit';
import type { VisioPictureAdjustment } from './edit-picture-adjust';

const png = Uint8Array.from(
	Buffer.from(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAABHNCSVQICAgIfAhkiAAAAAFzUkdCAK7OHOkAAAALSURBVAiZY2AAAgAABQABYlUyiAAAAABJRU5ErkJggg==',
		'base64',
	),
);
const picture = async (): Promise<Uint8Array> =>
	(
		await editVsdx(await createVsdx(), [
			{
				type: 'insert-picture',
				pageId: '0',
				shapeId: '1',
				x: 4.25,
				y: 5.5,
				width: 2,
				height: 1,
				image: png,
			} as VisioEdit,
		])
	).bytes;
const shapeOf = async (bytes: Uint8Array) =>
	(await parseVsdx(bytes)).pages[0]!.shapes.find((shape) => shape.id === '1')!;
const PAGE = 'visio/pages/page1.xml';
/** The drawing with text of its page part replaced. */
async function patched(bytes: Uint8Array, from: string | RegExp, to: string) {
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file(PAGE)!.async('string');
	expect(xml).toMatch(from);
	zip.file(PAGE, xml.replace(from, to));
	return zip.generateAsync({ type: 'uint8array' });
}
const adjust = (patch: Partial<Record<VisioPictureAdjustment, number>>): VisioEdit =>
	({ type: 'set-picture-adjust', pageId: '0', shapeId: '1', ...patch }) as VisioEdit;
const crop = (mode: 'square' | 'reset'): VisioEdit =>
	({ type: 'crop-picture', pageId: '0', shapeId: '1', crop: mode }) as VisioEdit;

describe('picture brightness and contrast', () => {
	it('writes the Brightness and Contrast cells and reports them when they are not neutral', async () => {
		const bytes = (await editVsdx(await picture(), [adjust({ brightness: 0.7, contrast: 0.3 })]))
			.bytes;
		expect((await shapeOf(bytes)).image).toMatchObject({ brightness: 0.7, contrast: 0.3 });
		const neutral = (await editVsdx(bytes, [adjust({ brightness: 0.5, contrast: 0.5 })])).bytes;
		const image = (await shapeOf(neutral)).image!;
		expect(image.brightness).toBeUndefined();
		expect(image.contrast).toBeUndefined();
	});

	it('rejects values outside 0 to 1 and an empty adjustment', async () => {
		await expect(editVsdx(await picture(), [adjust({ brightness: 1.5 })])).rejects.toMatchObject({
			code: 'INVALID_EDIT',
		});
		await expect(editVsdx(await picture(), [adjust({})])).rejects.toMatchObject({
			code: 'INVALID_EDIT',
		});
	});
});

describe('the other Image Properties of a picture', () => {
	it('writes gamma, transparency and the filters, and back to neutral', async () => {
		const values = { gamma: 2, transparency: 0.3, blur: 0.2, sharpen: 0.4, denoise: 0.1 };
		const { bytes } = await editVsdx(await picture(), [adjust(values)]);
		const { transparency, ...rest } = values;
		expect((await shapeOf(bytes)).image).toMatchObject({ ...rest, opacity: 1 - transparency });
		const neutral = { gamma: 1, transparency: 0, blur: 0, sharpen: 0, denoise: 0 };
		const image = (await shapeOf((await editVsdx(bytes, [adjust(neutral)])).bytes)).image!;
		expect(image.opacity).toBe(1);
		for (const key of ['gamma', 'blur', 'sharpen', 'denoise'] as const)
			expect(image[key]).toBeUndefined();
	});

	it.each([{ gamma: 0 }, { gamma: 1001 }, { blur: -0.1 }, { transparency: 1.1 }, { denoise: NaN }])(
		'refuses %o',
		async (values) => {
			await expect(editVsdx(await picture(), [adjust(values)])).rejects.toMatchObject({
				code: 'INVALID_EDIT',
			});
		},
	);

	it('replaces a formula but not one that guards the cell', async () => {
		const formula = (source: string) => `<Cell N="Gamma" V="3" F="${source}"/><Cell N="PinX"`;
		const base = await picture();
		const plain = await patched(base, '<Cell N="PinX"', formula('1+2'));
		const { bytes } = await editVsdx(plain, [adjust({ gamma: 2 })]);
		expect(await (await JSZip.loadAsync(bytes)).file(PAGE)!.async('string')).toContain(
			'<Cell N="Gamma" V="2"/>',
		);
		const guarded = await patched(base, '<Cell N="PinX"', formula('GUARD(3)'));
		await expect(editVsdx(guarded, [adjust({ gamma: 2, blur: 1 })])).rejects.toMatchObject({
			code: 'EDIT_PROTECTED_CELL',
		});
	});
});

describe('picture crop', () => {
	it.each(['EMF plain', 'WMF plain'])(
		'crops %s and lets the picture follow its frame, as Visio reads the cells',
		async (name) => {
			// Opened in Visio 16 the same edit gives the same cells, and Shape.Resize the same picture.
			const source = new Uint8Array(
				readFileSync(new URL('./__fixtures__/metafile-adjustments-native.vsdx', import.meta.url)),
			);
			const metafileConverter = convertMetafileToSvgTree as VisioMetafileTreeConverter;
			const page = async (bytes: Uint8Array) =>
				(await parseVsdx(bytes, { metafileConverter })).pages[0]!;
			const { id: pageId, shapes } = await page(source);
			const { id: shapeId } = shapes.find((shape) => shape.name === name)!;
			const target = { pageId, shapeId };
			const frame = async (bytes: Uint8Array) =>
				(await page(bytes)).shapes.find((shape) => shape.id === shapeId)!;
			const placed = (shape: VisioShape) => (shape.foreignVector ?? shape.image)!;
			const resize = async (bytes: Uint8Array, width: number) =>
				(await editVsdx(bytes, [{ type: 'resize-shape', ...target, width, height: 0.6 }])).bytes;
			const oblong = await patched(source, /(<Cell N="(?:Img)?Width" V=)"0.6"/g, '$1"0.9"');
			const cropped = (
				await editVsdx(oblong, [{ type: 'crop-picture', ...target, crop: 'square' }])
			).bytes;
			const square = await frame(cropped);
			expect(square.width).toBeCloseTo(0.6);
			expect(placed(square).x).toBeCloseTo(-0.15);
			expect(placed(square).width).toBeCloseTo(0.9);
			const wide = await frame(await resize(cropped, 1.2));
			expect(placed(wide).x).toBeCloseTo(-0.3);
			expect(placed(wide).width).toBeCloseTo(1.8);
			expect(placed(wide).height).toBeCloseTo(0.6);
		},
	);

	it('refuses a picture protected against cropping', async () => {
		const locked = await patched(
			await picture(),
			'<Cell N="PinX"',
			'<Cell N="LockCrop" V="1"/><Cell N="PinX"',
		);
		await expect(editVsdx(locked, [crop('square')])).rejects.toMatchObject({
			code: 'EDIT_PROTECTED_CELL',
		});
	});

	it('crops the longer side equally so the picture is square, keeping its scale and place', async () => {
		const shape = await shapeOf(
			await editVsdx(await picture(), [crop('square')]).then((r) => r.bytes),
		);
		expect(shape.width).toBeCloseTo(1);
		expect(shape.height).toBeCloseTo(1);
		expect(shape.image?.x).toBeCloseTo(-0.5);
		expect(shape.image).toMatchObject({ width: 2, height: 1 });
	});

	it('restores the whole picture on reset', async () => {
		const squared = (await editVsdx(await picture(), [crop('square')])).bytes;
		const reset = await shapeOf((await editVsdx(squared, [crop('reset')])).bytes);
		expect(reset.width).toBeCloseTo(2);
		expect(reset.height).toBeCloseTo(1);
		expect(reset.image).toMatchObject({ x: 0, y: 0, width: 2, height: 1 });
	});

	it.each([
		['level', 0, 0],
		['flipped left to right', 1, 0],
		['flipped top to bottom', 0, 1],
		['flipped both ways', 1, 1],
	])('leaves a picture where it is, %s', async (_, flipX, flipY) => {
		/** The corners of the picture on the page: the first lower left, then the opposite one. */
		const corners = async (bytes: Uint8Array) => {
			const { transform, image } = await shapeOf(bytes);
			const [a, b, c, d, e, f] = transform;
			const { x = 0, y = 0, width = 0, height = 0 } = image!;
			const place = (u: number, v: number) => [a * u + c * v + e, b * u + d * v + f];
			return [...place(x, y), ...place(x + width, y + height)];
		};
		// Cropped unevenly, and turned over a local pin away from the middle.
		const source = await patched(
			await patched(await picture(), /<Cell N="(LocPin|Flip|Img(Offset|Width|Height))[^>]*>/g, ''),
			'<Cell N="PinX"',
			`<Cell N="LocPinX" V="0.4"/><Cell N="LocPinY" V="0.3"/><Cell N="FlipX" V="${flipX}"/><Cell N="FlipY" V="${flipY}"/>` +
				'<Cell N="ImgWidth" V="2.5"/><Cell N="ImgHeight" V="1.7"/><Cell N="ImgOffsetX" V="-0.4"/><Cell N="ImgOffsetY" V="-0.2"/><Cell N="PinX"',
		);
		const before = await corners(source);
		for (const mode of ['square', 'reset'] as const) {
			const after = await corners((await editVsdx(source, [crop(mode)])).bytes);
			after.forEach((value, index) => expect(value, mode).toBeCloseTo(before[index]!, 9));
		}
	});

	it('refuses a shape that is not a picture', async () => {
		const bytes = (
			await editVsdx(await createVsdx(), [
				{ type: 'create-rectangle', pageId: '0', shapeId: '1', x: 1, y: 1, width: 1, height: 1 },
			])
		).bytes;
		await expect(editVsdx(bytes, [crop('square')])).rejects.toMatchObject({
			code: 'EDIT_TARGET_NOT_FOUND',
		});
	});
});
