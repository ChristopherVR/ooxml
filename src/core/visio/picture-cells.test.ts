import { readFileSync } from 'node:fs';
import { describe, expect, it, vi } from 'vitest';
import { decodePng } from '../drawingml/raster-decode';
import { parseXml } from '../xml/index';
import { decodeInspectedJpeg } from '../drawingml/jpeg-raster';
import { inspectRasterImageStructure } from '../drawingml/raster-image';
import { editVsdx } from './edit';
import type { VisioImage, VisioPage } from './model';
import { parseVsdx } from './parser';
import { adjustedPicture } from './picture-cells';
import { readSheet } from './sheet';
import { cell, xml } from './test-fixtures';
import { VISIO_RASTER_IMAGE_LIMITS } from './media';
import { visioPictureTone } from './ui/picture-tone';
import { assertViewableDocument } from './ui/scene-validation';
import { copySnapshotScene } from './ui/snapshot-scene';
import native from './__fixtures__/picture-adjust-native.json';

const fixture = new Uint8Array(
	readFileSync(new URL('./__fixtures__/picture-adjust-native.vsdx', import.meta.url)),
);
const images = async (bytes: Uint8Array = fixture) => {
	const drawing = await parseVsdx(bytes);
	const byName = new Map(drawing.pages[0]!.shapes.map((shape) => [shape.name, shape]));
	return { drawing, image: (name: string) => byName.get(name)!.image! };
};
const FRAME: VisioImage = {
	mimeType: 'image/png',
	bytes: new Uint8Array(1),
	pixelWidth: 1,
	pixelHeight: 1,
};
/** Held to Visio by `picture-filters.test.ts`. */
const FILTERED = /blur|sharpen|denoise/;

/** The picture as the page paints it over white: tone per channel, then its two opacities. */
async function painted(image: VisioImage) {
	const jpeg = image.mimeType === 'image/jpeg';
	const { width, rgb, alpha } = jpeg
		? (await decodeInspectedJpeg(
				image.bytes,
				inspectRasterImageStructure(image.bytes, VISIO_RASTER_IMAGE_LIMITS),
			))!
		: { alpha: undefined, ...decodePng(image.bytes)! };
	const tone = visioPictureTone(image) ?? { slope: 1, intercept: 0, exponent: 1 };
	return (x: number, y: number, channel = 0) => {
		const at = y * width + x;
		const linear = (tone.slope * rgb[at * 3 + channel]!) / 255 + tone.intercept;
		const level = Math.round(255 * Math.max(0, Math.min(1, linear)));
		const value = Math.floor(255 * (level / 255) ** tone.exponent + 1e-6);
		const cover = ((alpha?.[at] ?? 255) / 255) * (image.opacity ?? 1);
		return value * cover + 255 * (1 - cover);
	};
}

describe('the Image Properties cells of a picture', () => {
	it('splits all 256 channel levels at Visio’s brightness threshold for full contrast', async () => {
		const read = (ext: string) =>
			new Uint8Array(
				readFileSync(new URL(`./__fixtures__/picture-light-native${ext}`, import.meta.url)),
			);
		const pictures = (await parseVsdx(read('.vsdx'))).pages[2]!.shapes;
		const { width, height, rgb } = decodePng(read('-levels.png'))!;
		expect(pictures).toHaveLength(8);
		for (const [i, shape] of pictures.entries()) {
			const pixel = await painted(shape.image!);
			const at = (v: number) => {
				const x = Math.floor((((i % 4) + ((v % 16) + 0.5) / 16) * width) / 4);
				const y = Math.floor(((Math.floor(i / 4) + (Math.floor(v / 16) + 0.5) / 16) * height) / 2);
				return rgb[(y * width + x) * 3];
			};
			const levels = Array.from({ length: 256 }, (_, v) => v);
			expect(
				levels.filter((v) => pixel(16 * (v % 16) + 8, 16 * Math.floor(v / 16) + 8) !== at(v)),
				shape.name,
			).toEqual([]);
		}
	});

	it('gives the colours Visio 16 gives', async () => {
		const { image } = await images();
		for (const { name, ramp, patches, see } of native.cases) {
			if (FILTERED.test(name) || name === 'cropped') continue;
			const picture = image(name);
			const pixel = await painted(picture);
			// In the middle of a flat colour the export shows the level itself. A brightness of 0.6 or
			// 0.7 gives whole levels, which Visio's own arithmetic takes for one less.
			const exact = picture.mimeType === 'image/png' && picture.opacity === 1;
			const whole = [0.6, 0.7].includes(picture.brightness ?? 0.5) ? 1 : 0;
			const at = (x: number, y: number) => [0, 1, 2].map((channel) => pixel(x, y, channel));
			patches.forEach((color, i) => {
				const ours = at(8 * i + 4, 36);
				const off = ours.map((value, channel) => value - color[channel]!);
				if (exact)
					expect([0, whole], `${name}, colour ${i}: ${ours}, Visio ${color}`).toEqual(
						expect.arrayContaining(off),
					);
				else for (const by of off) expect(Math.abs(by), `${name}, colour ${i}`).toBeLessThan(3);
			});
			const clipped = name === 'clipped';
			see.slice(0, clipped ? 4 : 5).forEach((value, i) => {
				const ours = pixel([24, 56, 80, 96, 112][i]!, 84);
				expect(Math.abs(ours - value), `${name}, opacity ${i}`).toBeLessThan(5);
			});
			// The export blends the pixels of the ramp, so a value lies between its neighbours.
			ramp.slice(0, clipped ? 10 : 12).forEach((value, i) => {
				const x = 32 + 8 * i;
				expect(value, `${name}, grey ${2 * x}`).toBeGreaterThanOrEqual(pixel(x - 1, 12) - 1);
				expect(value, `${name}, grey ${2 * x}`).toBeLessThanOrEqual(pixel(x + 1, 12) + 1);
			});
		}
	});

	it('reads the cells of a picture and of its master', async () => {
		const { image } = await images();
		expect(image('from the master')).toMatchObject({ brightness: 0.7, gamma: 1.5 });
		expect(image('over the master')).toMatchObject({ gamma: 1.5 });
		expect(image('over the master')).not.toHaveProperty('brightness');
		expect(image('transparency 0.5').opacity).toBe(0.5);
		expect(visioPictureTone(image('neutral'))).toBeUndefined();
	});

	it.each([
		[{ Brightness: 1.5, Contrast: -0.5, Transparency: 1.01, Blur: 2, Denoise: -1 }, {}],
		[
			{ Brightness: 1, Contrast: 0, Gamma: 0 },
			{ brightness: 1, contrast: 0, gamma: 1 / 32 },
		],
		[{ Brightness: -0.01, Gamma: -1 }, { gamma: 1 / 32 }],
		[{ Contrast: 1.01, Gamma: 1e6 }, { gamma: 1000 }],
	])('ignores a fraction outside 0 to 1 and bounds gamma: %o', (cells, expected) => {
		const contents = Object.entries(cells).map(([name, value]) => cell(name, value));
		const sheet = readSheet(parseXml(xml('Shape', contents.join(''))).documentElement);
		const report = vi.fn();
		const image = { ...FRAME };
		expect(adjustedPicture(image, sheet, report)).toEqual({ ...FRAME, opacity: 1, ...expected });
		expect(report).not.toHaveBeenCalled();
	});

	it('keeps the tone on a page with a drawing scale', async () => {
		const scale = { page: 1, drawing: 2, unit: 'FT' as const };
		const { drawing } = await images();
		const edit = { type: 'set-page-setup' as const, pageId: drawing.pages[0]!.id, scale };
		const scaled = await images((await editVsdx(fixture, [edit])).bytes);
		const { width, brightness, gamma } = scaled.image('brightness 0.75, gamma 2');
		expect(width).toBeCloseTo(0.64);
		expect({ brightness, gamma }).toEqual({ brightness: 0.75, gamma: 2 });
	});

	it('keeps the cells in a copied scene and refuses one out of range', async () => {
		const { drawing } = await images();
		const filtered = copySnapshotScene(drawing).pages[0]!.shapes.flatMap(({ name, image }) =>
			image?.blur || image?.sharpen || image?.denoise ? [name] : [],
		);
		expect(filtered).toEqual(
			native.cases.map((item) => item.name).filter((name) => FILTERED.test(name)),
		);
		const find = (pages: readonly VisioPage[]) =>
			pages[0]!.shapes.find((shape) => shape.name === 'gamma 4')!.image!;
		expect(find(copySnapshotScene(drawing).pages).gamma).toBe(4);
		assertViewableDocument(drawing);
		for (const [cell, value] of [
			['gamma', 0],
			['brightness', 2],
			['contrast', Number.NaN],
			['blur', 1.5],
			['denoise', -1],
		] as const) {
			const broken = structuredClone(drawing);
			find(broken.pages)[cell] = value;
			expect(() => assertViewableDocument(broken)).toThrow(`image ${cell}`);
		}
	});
});
