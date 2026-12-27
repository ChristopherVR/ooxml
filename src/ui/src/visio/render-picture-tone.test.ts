import { afterEach, describe, expect, it, vi } from 'vitest';
import { demoDocument } from 'ooxml-core/visio/ui';
import type { VisioImage } from 'ooxml-core/visio';
import type { PdfImageResource } from 'ooxml-core/pdf/write';
import { exportPageSvg } from './export-svg';
import { bakePictureTones } from './pdf-picture-tone';
import { rasterFixture } from './__fixtures__/raster-fixtures.mjs';

const GREYS = [0, 64, 128, 192, 255];
/** The decoded picture: five greys, half opaque. */
vi.mock('../export/pdf-image', () => ({
	decodePdfImage: async (
		_doc: Document,
		_href: string,
		_side: number | undefined,
		adjust: (rgba: Uint8ClampedArray) => void,
	): Promise<PdfImageResource> => {
		const rgba = Uint8ClampedArray.from(GREYS.flatMap((grey) => [grey, grey, grey, 128]));
		adjust(rgba);
		return { width: 5, height: 1, data: Uint8Array.from(rgba) };
	},
}));

const raster = rasterFixture();
function exported(...pictures: Partial<VisioImage>[]): Element {
	const model = structuredClone(demoDocument);
	const page = model.pages[0]!;
	pictures.forEach((over, index) => {
		page.shapes[index]!.image = {
			...raster,
			x: 0,
			y: 0,
			width: 1,
			height: 1,
			...over,
		};
	});
	const text = exportPageSvg(model).svg;
	return new DOMParser().parseFromString(text, 'image/svg+xml').documentElement;
}
const steps = (svg: Element) =>
	Array.from(svg.querySelectorAll('filter[id^="visio-image-adjust-"] feFuncG'), (func) => [
		func.getAttribute('type'),
		Number(func.getAttribute('slope') ?? func.getAttribute('exponent')),
		Number(func.getAttribute('intercept')),
	]);

afterEach(() => vi.clearAllMocks());

describe('brightness, contrast and gamma of a picture', () => {
	it.each([
		[{ brightness: 0.75 }, [['linear', 1, 0.5]]],
		[{ contrast: 0.75 }, [['linear', 2, -0.5]]],
		[{ contrast: 0.25 }, [['linear', 0.5, 0.25]]],
		[{ gamma: 2 }, [['gamma', 0.5, 0]]],
		[
			{ brightness: 0.75, contrast: 0.75, gamma: 4 },
			[
				['linear', 2, 0.25],
				['gamma', 0.25, 0],
			],
		],
	])('exports %o as colour transfers', (cells, expected) => {
		const found = steps(exported(cells));
		expect(found.map(([type]) => type)).toEqual(expected.map(([type]) => type));
		expected.forEach(([, slope, intercept], i) => {
			expect(found[i]![1]).toBeCloseTo(slope as number, 5);
			expect(found[i]![2]).toBeCloseTo(intercept as number, 2);
		});
	});

	it('has no filter for a neutral picture', () => {
		expect(steps(exported({}))).toEqual([]);
	});

	it('gives each such picture of a PDF its own colours', async () => {
		const svg = exported({ brightness: 0.75 }, { gamma: 2 }, { gamma: 2 }, {});
		const images = new Map<string, PdfImageResource>();
		await bakePictureTones(document, svg, images);
		const greys = [...images.values()].map((image) =>
			Array.from(image.data).filter((_, i) => i % 4 === 1),
		);
		expect(greys).toEqual([
			[127, 191, 255, 255, 255],
			[0, 128, 181, 221, 255],
		]);
		expect([...images.values()][0]!.data[3]).toBe(128);
		const uses = Array.from(svg.querySelectorAll('use'), (use) => [
			use.getAttributeNS('http://www.w3.org/1999/xlink', 'href')!.split(':')[0],
			use.hasAttribute('filter'),
		]);
		expect(uses.slice(0, 3)).toEqual(Array(3).fill(['visio-picture-tone', false]));
		expect(uses[3]![0]).toMatch(/^#/);
	});
});
