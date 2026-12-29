import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { decodePng } from '../../drawingml/raster-decode';
import { encodePng } from '../../drawingml/raster-encode';
import { solidRender, type SolidRender } from '../scene-3d';
import { parseVsdx } from '../parser';
import type { VisioShape, VisioStyle } from '../model';
import { demoDocument } from '../ui/demo-document';
import { solidBudget, solidNotices, solidParts, type SolidBudget } from '.';
import { bevelSurface } from './bevel-profiles';
import { newLit, shapeLight } from './light-rigs';
import { litColor } from './solid-paint';
import { loadSolidPictureDecoder } from './solid-picture';

const turned = { x: 0.6, y: 0.4, z: 0, perspective: 0, keepTextFlat: false };
function shapeOf(style: Partial<VisioStyle>, path = 'M 0 0 L 1 0 L 1 1 L 0 1 Z'): VisioShape {
	const shape = structuredClone(demoDocument.pages[0]!.shapes[0]!);
	return Object.assign(shape, {
		width: 1,
		height: 1,
		children: [],
		geometry: [{ path, fill: true, stroke: true }],
		style: {
			...shape.style,
			fill: '#808080',
			fillOpacity: 1,
			linePattern: 0,
			bevel: { type: 1, width: 0.2, height: 0.2 },
			...style,
		},
	});
}
const budget = (): SolidBudget =>
	solidBudget([{ ...demoDocument.pages[0]!, shapes: [shapeOf({})] }]);
const IDENTITY = [1, 0, 0, 1, 0, 0] as const;
const draw = (shape: VisioShape, left = budget()) => {
	const solid: SolidRender | undefined = solidRender(shape, [...IDENTITY], undefined);
	return solidParts(shape, solid, 1, left);
};
const pixels = (href: string) =>
	decodePng(Uint8Array.from(atob(href.split(',')[1]!), (c) => c.charCodeAt(0)))!;

describe('pictures on a bevel', () => {
	it('lights the front and back of grey pictures and tiles alike under all fifteen lights', async () => {
		const fixture = (ext: string) =>
			new Uint8Array(
				readFileSync(new URL(`../__fixtures__/picture-light-native${ext}`, import.meta.url)),
			);
		const page = (await parseVsdx(fixture('.vsdx'))).pages[1]!;
		const { width, height, rgb } = decodePng(fixture('-faces.png'))!;
		const shapes = page.shapes.slice(1);
		expect(shapes).toHaveLength(60);
		for (const shape of shapes) {
			const parts = draw(shape)!;
			const colour = shape.image ? litColor('#808080', parts.pictureLight!) : parts.style.fill;
			const [a, b, c, d, x, y] = shape.transform;
			const column = Math.floor(
				((x + (a * shape.width + c * shape.height) / 2) * width) / page.width,
			);
			const row = Math.floor(
				(1 - (y + (b * shape.width + d * shape.height) / 2) / page.height) * height,
			);
			const at = (row * width + column) * 3;
			expect(colour.toLowerCase(), shape.name).toBe(
				'#' + Buffer.from(rgb.slice(at, at + 3)).toString('hex'),
			);
		}
	});

	const picture = () => {
		const shape = shapeOf({ fill: 'none', bevel: { type: 5, width: 0.1, height: 0.1 } });
		shape.image = {
			bytes: encodePng(2, 1, Uint8Array.of(64, 128, 0, 0, 0, 255), Uint8Array.of(128, 255)),
			pixelWidth: 2,
			pixelHeight: 1,
			mimeType: 'image/png',
		};
		return shape;
	};

	it('keeps a picture separate from its frame and shows the frame through its clear places', () => {
		const shape = picture();
		Object.assign(shape.style, { linePattern: 1, lineWidth: 0.1, lineColor: '#ff0000' });
		const parts = draw(shape)!;
		expect(parts.layers).toHaveLength(2);
		const [frame, own] = parts.layers;
		expect(frame!.picture!.width).toBeGreaterThan(own!.picture!.width);
		const { width, height, alpha } = pixels(own!.picture!.href);
		const middle = Math.floor(height / 2) * width;
		expect(alpha![middle + Math.floor(width / 4)]).toBe(128);
		expect(alpha![middle + Math.floor(width * 0.75)]).toBe(255);
	});

	it('shares the read but distinguishes the source, crop, clip and adjustments in the paint', () => {
		const shape = picture();
		const all = budget();
		const paint = () => {
			const parts = draw(shape, all)!;
			return (parts.pictureOverlay ?? parts.layers[0])!.picture!.href;
		};
		const first = paint();
		const left = all.pictures.pixels;
		expect(paint()).toBe(first);
		shape.image!.gamma = 2;
		expect(paint()).not.toBe(first);
		delete shape.image!.gamma;
		shape.image!.x = 0.25;
		expect(paint()).not.toBe(first);
		delete shape.image!.x;
		shape.pictureClip = 'M 0 0 L 1 0 L 0 1 Z';
		expect(paint()).not.toBe(first);
		delete shape.pictureClip;
		expect(all.pictures.pixels).toBe(left);
		shape.image!.bytes = encodePng(2, 1, Uint8Array.of(4, 18, 0, 0, 0, 55));
		expect(paint()).not.toBe(first);
		expect(all.pictures.pixels).toBeLessThan(left);
	});

	it('keeps the flat lit picture if a source or bevel is too large or cannot be sampled', () => {
		for (const reason of ['pixels', 'bytes', 'places', 'unsupported', 'blur']) {
			const all = budget();
			const shape = picture();
			if (reason === 'places') all.places = 0;
			if (reason === 'blur') shape.image!.blur = 0.2;
			if (reason === 'unsupported') shape.image!.bytes = new Uint8Array(15);
			if (reason === 'pixels' || reason === 'bytes') all.pictures[reason] = 1;
			const parts = draw(shape, all)!;
			expect(parts.paintedPicture).toBeUndefined();
			expect(parts.pictureLight).toBeDefined();
			expect(solidNotices(all).join()).toContain('without their beveled edges');
		}
	});

	it('keeps the source behind just the edge light on an opaque still GIF', async () => {
		await loadSolidPictureDecoder('gif');
		const shape = picture();
		// A one-pixel GIF with a comment and its LZW stream split over one-byte sub-blocks.
		const gif = Buffer.from('R0lGODlhAQABAIAAAP///wAAACwAAAAAAQABAAACAkQBADs=', 'base64');
		shape.image = {
			mimeType: 'image/gif',
			bytes: Uint8Array.of(
				...gif.subarray(0, 19),
				33,
				254,
				1,
				44,
				1,
				59,
				0,
				...gif.subarray(19, 30),
				1,
				68,
				1,
				1,
				0,
				59,
			),
			pixelWidth: 1,
			pixelHeight: 1,
		};
		const parts = draw(shape)!;
		expect(parts.pictureOverlay?.picture?.whole).toBe(false);
		expect(parts.paintedPicture).toBeUndefined();
	});

	it('only casts a solid quadrilateral when every pixel of the projected picture is covered', () => {
		const shape = picture();
		shape.style.rotation3d = { ...turned, perspective: 1 };
		expect(draw(shape)!.pictureShadow).toBeUndefined();
		shape.image!.bytes = encodePng(2, 1, Uint8Array.of(64, 128, 0, 0, 0, 255));
		expect(draw(shape)!.pictureShadow).toBeTruthy();
		shape.image!.width = 0.75;
		expect(draw(shape)!.pictureShadow).toBeUndefined();
		shape.image!.x = -0.25;
		shape.image!.width = 1.25;
		expect(draw(shape)!.pictureShadow).toBeTruthy();
		shape.pictureClip = 'M 0 0 L 1 0 L 0 1 Z';
		expect(draw(shape)!.pictureShadow).toBeUndefined();
	});

	it('places the back at depth even when the bevel has no pixels to sample', () => {
		const shape = picture();
		shape.style.rotation3d = { ...turned, x: 2.4 };
		shape.style.extrusion = { depth: 0.35, color: '#444444' };
		shape.image!.blur = 0.5;
		const all = budget();
		const drawn = draw(shape, all)!;
		expect(drawn.paintedPicture).toBeUndefined();
		expect(drawn.backPicture?.underWalls).toBe(true);
		const { projection, behind } = solidRender(shape, [...IDENTITY])!;
		expect(drawn.backPicture!.solid.projection.point(0, 0)).toEqual(
			projection.point(0, 0, -behind),
		);
		expect(drawn.walls.length).toBeGreaterThan(0);
		expect(solidNotices(all).join()).toContain('without their beveled edges');
		delete shape.image!.blur;
		shape.style.bevel = { type: 0, width: 0, height: 0 };
		expect(draw(shape, all)!.backPicture?.underWalls).toBe(true);
		expect(all.pictures.read.size).toBe(0);
		shape.style.fill = '#040405';
		expect(draw(shape)!.backPicture?.underWalls).toBe(false);
		const limited = budget();
		limited.paths = 0;
		expect(draw(shape, limited)!.backPicture).toBeUndefined();
		expect(limited.shortPaths).toBe(true);
	});

	it('retains the centre of a reversed bevel if the walls do not fit', () => {
		const shape = picture();
		shape.style.rotation3d = { ...turned, x: 2.4, y: 0 };
		shape.style.extrusion = { depth: 0.35, color: '#444444' };
		const limited = budget();
		limited.paths = 4;
		const parts = draw(shape, limited)!;
		expect(limited.shortPaths).toBe(true);
		expect(parts.backPicture).toBeUndefined();
		const { width, height, alpha } = pixels(parts.layers[0]!.picture!.href);
		expect(alpha![Math.floor(height / 2) * width + Math.floor(width / 2)]).toBeGreaterThan(0);
	});

	it('needs no image data to draw the wire frame, even with no light or bevel size', () => {
		const all = budget();
		const shape = picture();
		shape.style.bevel = { type: 0, width: 0, height: 0, material: 8 };
		expect(draw(shape, all)!.layers[0]!.frame[0]!.hollow).toBe(true);
		expect(all.pictures.read.size).toBe(0);
		delete shape.image;
		shape.style.fill = '#889900';
		expect(draw(shape)!.layers[0]!.frame[0]!.hollow).toBe(true);
	});
});

describe('the cross sections of bevels', () => {
	it.each(Array.from({ length: 12 }, (_, i) => i + 1))('%i is as high as it says', (type) => {
		const { points, heights, slopes } = bevelSurface(type);
		expect(points[0]).toEqual({ t: 0, h: 0 });
		expect(points.at(-1)!.t).toBe(1);
		expect(Math.abs(Math.max(...heights) - 1)).toBeLessThan(0.01);
		expect(slopes.every(Number.isFinite)).toBe(true);
	});
	it('keeps long straight pieces flat beside a round corner', () => {
		// The ledge of a cross, and its top.
		const { slopes } = bevelSurface(3);
		expect(slopes[Math.round(0.25 * 1024)]).toBeCloseTo(0, 5);
		expect(slopes[Math.round(0.7 * 1024)]).toBeCloseTo(0, 5);
	});
});

describe('the parts of a solid', () => {
	it('is flat without a light, a bevel or a depth', () => {
		expect(draw(shapeOf({ bevel: { type: 0, width: 0, height: 0 } }))).toBeUndefined();
		expect(draw(shapeOf({ bevel: undefined } as object))).toBeUndefined();
	});
	it('gives a flat face the color of its light', () => {
		const plain = draw(shapeOf({}))!;
		const lit = draw(shapeOf({ bevel: { type: 0, width: 0, height: 0, lighting: 5 } }))!;
		expect(plain.style.fill).toBe('#858585');
		expect(lit.style.fill).not.toBe(plain.style.fill);
		expect(lit.layers[0]!.picture).toBeUndefined();
	});
	it('reflects no lamp in material 9 that is behind the surface', () => {
		const lights = [1, 5, 9].map((material) =>
			shapeLight({ type: 5, width: 1, height: 1, material }),
		);
		const around = Array.from({ length: 200 }, (_, i) => {
			const [z, angle] = [1 - (2 * i + 1) / 200, i * 2.4];
			const flat = Math.sqrt(1 - z * z);
			return [flat * Math.cos(angle), flat * Math.sin(angle), z] as const;
		});
		const seen = around.flatMap((normal) =>
			around
				.filter((view) => normal.reduce((sum, n, i) => sum + n * view[i]!, 0) > 0)
				.map((view) =>
					lights.map((light) => {
						const lit = newLit();
						light(...normal, ...view, lit);
						return lit;
					}),
				),
		);
		// The first material shows no more than the even light where no lamp is in front.
		const dark = Math.min(...seen.map(([matt]) => matt!.times[1]));
		const behind = seen.filter(([matt]) => matt!.times[1] === dark);
		expect(Math.max(...behind.map(([, glossy]) => glossy!.plus[1]))).toBeGreaterThan(0.3);
		expect(Math.max(...behind.map(([, , own]) => own!.plus[1]))).toBe(0);
	});
	it('puts only what differs from the face in the picture of a flat solid', () => {
		const { picture } = draw(shapeOf({}))!.layers[0]!;
		const { width, height, alpha } = pixels(picture!.href);
		expect(picture!.whole).toBe(false);
		expect(alpha![Math.floor(height / 2) * width + Math.floor(width / 2)]).toBe(0);
		expect(Math.max(...alpha!)).toBeGreaterThan(100);
	});
	it('draws the visible walls of a depth from far to near, and the back from behind', () => {
		const extrusion = { depth: 0.3, color: '#ff0000' };
		const front = draw(shapeOf({ rotation3d: turned, extrusion }))!;
		expect(front.away).toBe(false);
		expect(front.walls).toHaveLength(2);
		const back = draw(shapeOf({ rotation3d: { ...turned, x: 2.8 }, extrusion }))!;
		expect(back.away).toBe(true);
		expect(back.hidden).toBe(true);
		expect(back.walls.length).toBeGreaterThan(2);
	});
	it('lights a wall unevenly with a perspective alone', () => {
		const extrusion = { depth: 1, color: '#808080' };
		const shaded = (perspective: number) =>
			draw(shapeOf({ rotation3d: { ...turned, x: -0.6, perspective }, extrusion }))!.walls.some(
				(wall) => wall.shade,
			);
		expect(shaded(0)).toBe(false);
		expect(shaded(1.5)).toBe(true);
	});
	it('draws the edges of a wire frame, and those behind it', () => {
		const wire = { type: 5, width: 0.1, height: 0.1, material: 8 };
		const [flat] = draw(shapeOf({ bevel: wire }))!.layers;
		expect(flat!.base).toEqual([]);
		expect(flat!.frame.map(({ hollow }) => hollow)).toEqual([true]);
		const [solid] = draw(
			shapeOf({ bevel: wire, rotation3d: turned, extrusion: { depth: 0.3, color: '#00ff00' } }),
		)!.layers;
		// Four edges in front, four behind and four between them.
		expect(solid!.frame[0]!.d.match(/M/g)).toHaveLength(12);
	});
	it('gives a line and each of its ends a solid of its own', () => {
		const line = shapeOf(
			{ fill: 'none', linePattern: 1, lineWidth: 0.1, endArrow: 4, startArrow: 4 },
			'M 0 0.5 L 1 0.5',
		);
		line.geometry = [{ ...line.geometry[0]!, fill: false }];
		const { layers, hidden } = draw(line)!;
		expect(layers).toHaveLength(3);
		expect(hidden).toBe(true);
		for (const layer of layers) expect(layer.picture).toBeDefined();
	});
	it('ends a line flat that is a solid, and leaves the dashes of an outline their caps', () => {
		const dashed = { linePattern: 2, lineWidth: 0.05, lineCap: 'round' } as const;
		expect(draw(shapeOf(dashed))!.style.lineCap).toBe('round');
		const line = shapeOf({ ...dashed, linePattern: 1, fill: 'none' }, 'M 0 0.5 L 1 0.5');
		line.geometry = [{ ...line.geometry[0]!, fill: false }];
		expect(draw(line)!.style.lineCap).toBe('butt');
	});
	it('gives each of many turned solids its bevel, and the same one again', () => {
		const deep = {
			bevel: { type: 5, width: 1 / 12, height: 1 / 12 },
			extrusion: { depth: 0.2, color: '#ff0000' },
			rotation3d: { ...turned, x: 0.5, y: 0.3 },
		};
		for (const [count, line] of [
			[40, {}],
			[24, { linePattern: 1, lineWidth: 0.05, lineOpacity: 0.5 }],
		] as const) {
			const shapes = Array.from({ length: count }, (_, i) => {
				const [w, h] = [1.5 + 0.003 * i, 1];
				const path = `M 0 0 L ${w} 0 L ${w} ${h} L 0 ${h} Z`;
				return Object.assign(shapeOf({ ...deep, ...line }, path), { width: w, height: h });
			});
			const render = () => {
				const all = solidBudget([{ ...demoDocument.pages[0]!, shapes }]);
				const drawn = shapes.map((shape) => draw(shape, all)!.layers.map((l) => l.picture?.href));
				expect(all.short).toBeUndefined();
				return drawn;
			};
			const first = render();
			expect(first.flat().every(Boolean)).toBe(true);
			expect(render()).toEqual(first);
		}
	});
	it('ends the walls at the face when there is no room for the bevel', () => {
		const deep = { extrusion: { depth: 0.3, color: '#ff0000' }, rotation3d: turned };
		const none = { ...budget(), solids: 0 };
		const shape = shapeOf(deep);
		const { walls, layers } = draw(shape, none)!;
		expect(none.short).toBe(true);
		expect(layers[0]!.picture).toBeUndefined();
		const { projection } = solidRender(shape, [...IDENTITY], undefined)!;
		const ends = walls.flatMap(({ d }) => [...d.matchAll(/(-?[\d.]+) (-?[\d.]+)/g)]);
		const met = [
			[0, 0],
			[1, 0],
			[1, 1],
			[0, 1],
		].filter(([x, y]) => {
			const corner = projection.point(x!, y!, 0);
			return ends.some(
				([, px, py]) => Math.hypot(Number(px) - corner.x, Number(py) - corner.y) < 1e-3,
			);
		});
		// Two walls are seen, and three corners of the face are theirs.
		expect(met).toHaveLength(3);
	});
	it('stops at a number of bevels', () => {
		const flat = Array.from({ length: 20_000 }, () => shapeOf({}));
		const all = solidBudget([{ ...demoDocument.pages[0]!, shapes: flat }]);
		expect(all.solids).toBeLessThan(10_000);
		expect(all.each * all.solids).toBeLessThanOrEqual(all.places);
	});
	it('lights a shape without working out its highlights again', () => {
		const from = performance.now();
		for (let i = 0; i < 50_000; i++) shapeLight({ type: 5, width: 1, height: 1, material: 4 });
		// Some seconds with a new table of the highlight each time.
		expect(performance.now() - from).toBeLessThan(1500);
	});
	it('says what it had no room for, and spends no more than that', () => {
		const deep = { extrusion: { depth: 0.3, color: '#ff0000' }, rotation3d: turned };
		const small = { ...budget(), places: 10, each: 10, paths: 1 };
		const parts = draw(shapeOf(deep), small)!;
		expect(small.short).toBe(true);
		expect(small.shortPaths).toBe(true);
		expect(solidNotices(small)).toHaveLength(2);
		expect(solidNotices(budget())).toEqual([]);
		expect(parts.walls).toEqual([]);
		expect(parts.layers.every(({ picture }) => !picture)).toBe(true);
		// Far more corners than can be a bevel are given up at once.
		const count = 20_000;
		const star = `M ${Array.from({ length: count }, (_, i) => {
			const [angle, far] = [(i * 2 * Math.PI) / count, i % 2 ? 0.5 : 0.05];
			return `${0.5 + far * Math.cos(angle)} ${0.5 + far * Math.sin(angle)}`;
		}).join(' L ')} Z`;
		const left = budget();
		const from = performance.now();
		draw(shapeOf({ ...deep, bevel: { type: 12, width: 1, height: 1 } }, star), left);
		expect(performance.now() - from).toBeLessThan(8000);
		expect(left.places).toBeGreaterThanOrEqual(0);
	});
	it('stays finite for shapes and bevels of any size', () => {
		for (const size of [1e-12, 1, 1e4])
			for (const bevel of [1e-12, 0.1, 9])
				for (const x of [0.6, Math.PI / 2, 2.8]) {
					const shape = shapeOf(
						{
							bevel: { type: 9, width: bevel, height: bevel },
							extrusion: { depth: bevel, color: '#ff0000' },
							contour: { size: bevel, color: '#0000ff' },
							rotation3d: { ...turned, x, perspective: 2 },
							linePattern: 1,
							lineWidth: bevel,
						},
						`M 0 0 L ${size} 0 L ${size} ${size} L 0 ${size} Z`,
					);
					Object.assign(shape, { width: size, height: size });
					expect(JSON.stringify(draw(shape))).not.toMatch(/NaN|Infinity/);
				}
	});
});
