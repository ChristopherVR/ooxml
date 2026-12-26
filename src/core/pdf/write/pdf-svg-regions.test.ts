import { describe, expect, it } from 'vitest';
import { buildVectorPdf, convertSvgPage, loadSvgRegions, parseSvgMarkup } from './index';

/** A page the way an exporter converts it: with what its patterns need. */
const convert = async (svg: Element, size: number) =>
	convertSvgPage(svg, size, size, new Map(), undefined, undefined, await loadSvgRegions(svg));

const latin1 = (bytes: Uint8Array) => new TextDecoder('latin1').decode(bytes);

interface Options {
	/** Attributes of the painted path. */
	path?: string;
	/** Attributes added to the pattern. */
	pattern?: string;
	/** Attributes added to the first region. */
	region?: string;
	/** Opacities of the two stops of both gradients. */
	opacity?: [number, number];
}

/** Two triangles over the bounding box, the way the Visio renderer writes a corner gradient. */
async function regions(options: Options = {}) {
	const [from, to] = options.opacity ?? [1, 1];
	const gradient = (id: string, turn: number) =>
		`<linearGradient id="${id}" gradientTransform="rotate(${turn} 0.5 0.5)"><stop offset="0" stop-color="#ff0000" stop-opacity="${from}"/><stop offset="1" stop-color="#0000ff" stop-opacity="${to}"/></linearGradient>`;
	const svg = await parseSvgMarkup(
		`<svg xmlns="http://www.w3.org/2000/svg"><defs>${gradient('a', 90)}${gradient('b', 0)}
		<pattern id="p" patternUnits="objectBoundingBox" patternContentUnits="objectBoundingBox" width="1" height="1" ${options.pattern ?? ''}>
			<path d="M 0 0 L 0 1 L 1 1 z" fill="url(#a)" ${options.region ?? ''}/>
			<path d="M 0 0 L 1 0 L 1 1 z" fill="url(#b)"/>
		</pattern></defs>
		<path d="M 1 1 L 3 1 L 3 2 L 1 2 Z" ${options.path ?? 'fill="url(#p)"'}/></svg>`,
	);
	return convert(svg!, 4);
}

describe('gradient regions of an SVG pattern', () => {
	it('fills a shape with one clipped axial shading per region', async () => {
		const { page, fallback, degraded } = await regions();
		expect([fallback, degraded]).toEqual([[], []]);
		expect([...page!.shadings.values()].map((shading) => shading.kind)).toEqual(['axial', 'axial']);
		// The shape's clip, then a region's clip, the tile's place and the region's own gradient.
		expect(page!.content).toContain('1 1 m\n3 1 l\n3 2 l\n1 2 l\nh\nW n\nq\n');
		expect(
			page!.content.match(/W n\n2 0 0 1 1 1 cm\n1 0 0 1 0 0 cm\n[^q]*\/Sh\d sh\nQ/g),
		).toHaveLength(2);
		expect(page!.groups.size).toBe(0);
		expect(latin1(buildVectorPdf([page!]))).toContain('/ShadingType 2 /ColorSpace /DeviceRGB');
	});

	it('lets neighbouring regions overlap by a hair, so no seam shows', async () => {
		const { page } = await regions();
		// 0.35 points at 72 points a unit: the left edge of the first triangle moves out from x = 1.
		expect(page!.content).toMatch(/^0\.99513\d+ 1 [ml]$/m);
	});

	it('places the tile where a flipped pattern repeats', async () => {
		// Flipped about y = 0, the tile over [1, 2] lies on [-2, -1] and repeats onto the shape.
		const { page, fallback } = await regions({ pattern: 'patternTransform="scale(1 -1)"' });
		expect(fallback).toEqual([]);
		expect(page!.content.match(/^2 0 0 -1 1 2 cm$/gm)).toHaveLength(2);
		// A shift of half a tile shows parts of two repetitions.
		const shifted = await regions({ pattern: 'patternTransform="translate(0 0.5)"' });
		expect(shifted.page!.shadings.size).toBe(4);
		expect(shifted.page!.content).toContain('2 0 0 1 1 0.5 cm');
		expect(shifted.page!.content).toContain('2 0 0 1 1 1.5 cm');
	});

	it('gives overlapping regions of one opacity to the group they form', async () => {
		const { page } = await regions({
			opacity: [0.5, 0.5],
			path: 'fill="url(#p)" fill-opacity="0.5"',
		});
		const group = page!.groups.get('Gr0')!;
		expect(group.box).toEqual([1, 1, 2, 1]);
		expect('shading' in group.mask && group.mask.shading.stops.map((stop) => stop.a)).toEqual([
			0.25, 0.25,
		]);
		expect(group.content.match(/ sh$/gm)).toHaveLength(2);
		expect(group.content).not.toContain('gs');
	});

	it('masks regions whose opacity fades and does not let them overlap', async () => {
		const { page, degraded } = await regions({ opacity: [1, 0.2] });
		expect(degraded).toEqual([]);
		expect([...page!.shadings.values()].every((shading) => shading.opacityMask)).toBe(true);
		expect(page!.content).toContain('/Sh0Mask gs');
		expect(page!.content).not.toMatch(/0\.995/);
	});

	it('strokes an outline with the regions as a tile', async () => {
		const { page, fallback } = await regions({
			path: 'fill="none" stroke="url(#p)" stroke-width="0.1" stroke-opacity="0.5"',
		});
		expect(fallback).toEqual([]);
		expect(page!.content).toMatch(/\/Pattern CS \/P0 SCN\n0\.1 w/);
		const text = latin1(buildVectorPdf([page!]));
		expect(text).toContain('/PatternType 1');
		expect(text).toContain('/Matrix [144 0 0 -72 72 216]');
		expect(text).toContain('/CA 0.5');
	});

	it('paints nothing on a shape without an area, as SVG does', async () => {
		const svg = await parseSvgMarkup(
			`<svg xmlns="http://www.w3.org/2000/svg"><defs><pattern id="p" patternUnits="objectBoundingBox" patternContentUnits="objectBoundingBox" width="1" height="1"><path d="M 0 0 L 1 0 L 1 1 z" fill="#ff0000"/></pattern></defs>
			<path d="M 0 1 L 2 1" fill="none" stroke="url(#p)"/></svg>`,
		);
		const { page, fallback } = await convert(svg!, 2);
		expect(fallback).toEqual([]);
		expect(page!.content).not.toMatch(/^S$|^sh$/m);
	});

	it('still falls back for other patterns', async () => {
		for (const options of [
			{ pattern: 'patternTransform="rotate(30)"' },
			{ pattern: 'viewBox="0 0 1 1"' },
			{ region: 'opacity="0.5"' },
			{ region: 'stroke="#000000"' },
		])
			expect((await regions(options)).fallback[0]).toMatch(/pattern fill/);
	});

	it('leaves the page to a picture when the code for regions was not passed', async () => {
		const pattern = (paint: string) =>
			parseSvgMarkup(
				`<svg xmlns="http://www.w3.org/2000/svg"><defs><pattern id="p" patternUnits="objectBoundingBox" patternContentUnits="objectBoundingBox" width="1" height="1"><path d="M 0 0 L 1 0 L 1 1 z" fill="#ff0000"/></pattern></defs><path d="M 0 0 L 2 0 L 2 2 Z" ${paint}/></svg>`,
			);
		for (const paint of ['fill="url(#p)"', 'fill="none" stroke="url(#p)"']) {
			const svg = (await pattern(paint))!;
			const { page, fallback } = convertSvgPage(svg, 2, 2, new Map());
			expect(page).toBeUndefined();
			expect(fallback[0]).toMatch(/pattern fill/);
			expect((await convert(svg, 2)).fallback).toEqual([]);
		}
	});

	it('loads the code for regions only for a drawing that may hold some', async () => {
		const load = async (body: string) =>
			loadSvgRegions(
				(await parseSvgMarkup(`<svg xmlns="http://www.w3.org/2000/svg">${body}</svg>`))!,
			);
		expect(await load('<pattern id="p" data-office-pattern="image"/>')).toBeUndefined();
		expect(await load('<rect width="1" height="1"/>')).toBeUndefined();
		expect(await load('<pattern patternContentUnits="objectBoundingBox"/>')).toBeDefined();
	});

	it('refuses more regions than an Office gradient can have', async () => {
		const many = '<path d="M 0 0 L 1 0 L 1 1 z" fill="#ff0000"/>'.repeat(1025);
		const svg = await parseSvgMarkup(
			`<svg xmlns="http://www.w3.org/2000/svg"><defs><pattern id="p" patternUnits="objectBoundingBox" patternContentUnits="objectBoundingBox" width="1" height="1">${many}</pattern></defs><path d="M 0 0 L 2 0 L 2 2 Z" fill="url(#p)"/></svg>`,
		);
		expect((await convert(svg!, 2)).fallback[0]).toMatch(/pattern fill/);
	});
});
