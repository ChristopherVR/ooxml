import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import type { VisioImage } from './model';
import { parseVsdx } from './parser';
import { decodePng, filterVisioPixels } from './picture-filters';
import { visioPictureTone } from './ui/picture-tone';
import native from './__fixtures__/picture-filters-native.json';

const fixture = (name: string) =>
	new Uint8Array(
		readFileSync(new URL(`./__fixtures__/picture-filters-native.${name}`, import.meta.url)),
	);

/** The picture as the page paints it, before its opacity. */
function painted(image: VisioImage) {
	const { width, height, rgb, alpha } = decodePng(image.bytes)!;
	const pixels = new Uint8ClampedArray(width * height * 4);
	for (let i = 0; i < width * height; i++) {
		pixels.set(rgb.subarray(i * 3, i * 3 + 3), i * 4);
		pixels[i * 4 + 3] = alpha?.[i] ?? 255;
	}
	filterVisioPixels(pixels, width, height, image);
	const tone = visioPictureTone(image);
	if (tone)
		for (let i = 0; i < pixels.length; i++) {
			if (i % 4 === 3) continue;
			const linear = (tone.slope * pixels[i]!) / 255 + tone.intercept;
			const level = Math.round(255 * Math.max(0, Math.min(1, linear))) / 255;
			pixels[i] = Math.floor(255 * level ** tone.exponent + 1e-6);
		}
	return { width, height, pixels };
}

/** What Visio's export makes of a pixel and its neighbours, at the middle of the pixel. */
const EXPORT = [-0.026, 0.0938, 0.8644, 0.0938, -0.026];
function exported({ width, height, pixels }: ReturnType<typeof painted>) {
	const held = (value: number, most: number) => Math.max(0, Math.min(most, value));
	const read = (x: number, y: number, channel: number) => {
		if (x < 0 || y < 0 || x >= width || y >= height) return 0;
		const at = (y * width + x) * 4;
		return channel === 3 ? pixels[at + 3]! : (pixels[at + channel]! * pixels[at + 3]!) / 255;
	};
	const along = (sample: (offset: number) => [number, number]): [number, number] => {
		let color = 0;
		let cover = 0;
		EXPORT.forEach((weight, i) => {
			const [c, a] = sample(i - 2);
			color += weight * c;
			cover += weight * a;
		});
		cover = held(cover, 255);
		return [held(color, cover), cover];
	};
	return (x: number, y: number, channel: number) => {
		const [color, cover] = along((down) =>
			along((across) => [read(x + across, y + down, channel), read(x + across, y + down, 3)]),
		);
		return color + 255 - cover;
	};
}

describe('the Blur, Sharpen and Denoise cells of a picture', async () => {
	const drawing = await parseVsdx(fixture('vsdx'));
	const visio = decodePng(fixture('png'))!;
	const picture = (name: string) =>
		drawing.pages[0]!.shapes.find((shape) => shape.name === name)!.image!;
	/** Mean and largest difference from Visio's export, in levels of 255. */
	function difference(name: string, image = picture(name)) {
		const index = native.cases.findIndex((item) => item.name === name);
		const ours = painted(image);
		expect([ours.width, ours.height]).toEqual(native.cases[index]!.size);
		const level = exported(ours);
		const left = 50 * (index % native.columns) + 5;
		const top = 50 * Math.floor(index / native.columns) + 5;
		let sum = 0;
		let most = 0;
		for (let y = 0; y < ours.height; y++)
			for (let x = 0; x < ours.width; x++)
				for (let channel = 0; channel < 3; channel++) {
					const at = ((top + y) * visio.width + left + x) * 3 + channel;
					const off = Math.abs(level(x, y, channel) - visio.rgb[at]!);
					sum += off;
					most = Math.max(most, off);
				}
		return { mean: sum / (ours.width * ours.height * 3), most };
	}

	// Those of a JPEG are in `e2e/visio/picture-filters.spec.ts`, with the decoder of a browser.
	const names = native.cases.map((item) => item.name).filter((name) => !name.startsWith('jpeg'));
	it.each(names)('paints %s as Visio 16 does', (name) => {
		const { mean, most } = difference(name);
		expect(mean).toBeLessThan(1.5);
		expect(most).toBeLessThan(12);
	});

	it('is far from Visio without them', () => {
		for (const [name, least] of [
			['blur 0.5', 30],
			['sharpen 0.55', 30],
			['denoise 1', 15],
			['all three', 15],
		] as const) {
			const { blur: _b, sharpen: _s, denoise: _d, ...plain } = picture(name);
			expect(difference(name, plain).mean).toBeGreaterThan(least);
		}
	});

	it('reads the cells and leaves the stored picture and the notes of the drawing alone', () => {
		expect(picture('blur and sharpen')).toMatchObject({ blur: 0.6, sharpen: 0.6 });
		expect(picture('all three')).toMatchObject({ blur: 0.3, sharpen: 1, denoise: 1 });
		expect(picture('from the master').blur).toBe(0.5);
		expect(picture('neutral').blur).toBeUndefined();
		expect(picture('blur 1').bytes).toEqual(picture('neutral').bytes);
		expect(drawing.diagnostics.map((note) => note.code)).not.toContain(
			'unsupported-picture-filter',
		);
	});
});
