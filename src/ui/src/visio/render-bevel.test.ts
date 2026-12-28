import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import type { VisioShape } from 'ooxml-core/visio';
import { demoDocument } from 'ooxml-core/visio/ui';
import { setupFormattingViewer as setup } from './__fixtures__/formatting-viewer';
import { loadSolidPainter } from './chart-painter';
import { renderPage } from './render-svg';
import { paintedAt } from './svg-paint.fixtures';
import { decodePng } from '../../../core/drawingml/raster-decode';

afterEach(() => document.body.replaceChildren());

beforeAll(loadSolidPainter);

it('draws the light of a bevel for its type, its light and its material', async () => {
	const ui = await setup();
	ui.selection();
	ui.press('bevel-angle');
	await ui.done();
	const shape = () => ui.controller.state.document!.pages[0]!.shapes[0]!;
	const draw = () => {
		const document = ui.controller.state.document!;
		const { svg, dispose } = renderPage(document, document.pages[0]!);
		dispose();
		const layers = svg.querySelector(`[data-shape-id="${shape().id}"] [data-bevel]`)!;
		return {
			type: layers.getAttribute('data-bevel-type'),
			picture: layers.querySelector('image')?.getAttribute('href'),
			layers,
		};
	};
	const angle = draw();
	expect(angle.type).toBe('5');
	expect(angle.picture).toMatch(/^data:image\/png;base64,/);
	expect(angle.layers.getAttribute('pointer-events')).toBe('none');
	expect(draw().picture).toBe(angle.picture);

	ui.press('bevel-circle');
	await ui.done();
	const circle = draw();
	expect(circle.picture).not.toBe(angle.picture);
	shape().style.bevel = { ...shape().style.bevel!, lighting: 5 };
	const relit = draw();
	expect(relit.picture).not.toBe(circle.picture);
	shape().style.bevel = { ...shape().style.bevel!, material: 7 };
	expect(draw().picture).not.toBe(relit.picture);
	// A wire frame has edges alone.
	shape().style.bevel = { ...shape().style.bevel!, material: 8 };
	const { picture, layers } = draw();
	expect(picture).toBeUndefined();
	expect([...layers.querySelectorAll('path')].map((path) => path.getAttribute('fill'))).toEqual([
		'none',
	]);
	ui.dispose();
	ui.controller.destroy();
});

it('fits the pinhole projection to the text of a shape drawn from projected paths', async () => {
	const ui = await setup();
	ui.selection();
	ui.press('bevel-circle');
	await ui.done();
	ui.press('rotation-3d-perspective-left');
	await ui.done();
	const document = ui.controller.state.document!;
	const perspective = renderPage(document, document.pages[0]!);
	const text = perspective.svg.querySelector('[data-solid-flat]')!;
	const numbers = (text.getAttribute('transform') ?? '')
		.replace(/^matrix\(|\)$/g, '')
		.split(' ')
		.map(Number);
	expect(numbers).toHaveLength(6);
	expect(numbers.every(Number.isFinite)).toBe(true);
	expect(text.querySelector('text, tspan, [data-text]')).not.toBeNull();
	// It converges in triangles that show it again, and is found where it was.
	expect(text.getAttribute('opacity')).toBe('0');
	const [content] = text.children;
	const cells = perspective.svg.querySelectorAll('[data-converging] > g > use');
	expect(cells.length).toBeGreaterThan(3);
	for (const cell of cells) expect(cell.getAttribute('href')).toBe(`#${content!.id}`);
	expect(cells[0]!.closest('[aria-hidden="true"]')).not.toBeNull();
	perspective.dispose();
	// The same text under the parallel isometric preset takes the parallel matrix instead.
	ui.press('rotation-3d-isometric-right-up');
	await ui.done();
	const parallel = renderPage(
		ui.controller.state.document!,
		ui.controller.state.document!.pages[0]!,
	);
	const flat = parallel.svg.querySelector('[data-solid-flat]')!;
	expect(flat.getAttribute('transform')).toMatch(/^matrix\(/);
	expect(flat.hasAttribute('opacity')).toBe(false);
	expect(parallel.svg.querySelector('[data-converging]')).toBeNull();
	parallel.dispose();
	ui.dispose();
	ui.controller.destroy();
});

it('turns the children of a group with it', async () => {
	const ui = await setup();
	const document = ui.controller.state.document!;
	const group = document.pages[0]!.shapes[0]!;
	const child = structuredClone(group);
	child.id = `${group.id}-child`;
	child.children = [];
	group.kind = 'group';
	group.children = [child];
	group.style = {
		...group.style,
		rotation3d: { x: 0.5, y: 0.2, z: 0, perspective: Math.PI / 3, keepTextFlat: false },
	};
	const outline = (page: ReturnType<typeof renderPage>) => {
		const own = page.svg.querySelector(`[data-shape-id="${child.id}"]`)!;
		return own.querySelector('[data-geometry]')!.getAttribute('d')!;
	};
	const rendered = renderPage(document, document.pages[0]!);
	const turned = outline(rendered);
	// The member is projected point by point with the group's camera, whatever its own turn is.
	expect(turned).toMatch(/^M [-\d. e]+ L /);
	child.style = { ...child.style, rotation3d: { ...group.style.rotation3d!, x: 1.2 } };
	const own = renderPage(document, document.pages[0]!);
	expect(outline(own)).toBe(turned);
	own.dispose();
	rendered.dispose();
	// In a group that is not turned the member keeps its own.
	group.style = { ...group.style };
	delete (group.style as { rotation3d?: unknown }).rotation3d;
	const plain = renderPage(document, document.pages[0]!);
	expect(outline(plain)).not.toBe(turned);
	plain.dispose();
	ui.dispose();
	ui.controller.destroy();
});

describe('the bevel of a turned or see-through shape', () => {
	const draw = (style: object, change?: (shape: VisioShape) => void) => {
		const document = structuredClone(demoDocument);
		const shape = document.pages[0]!.shapes[0]!;
		document.pages[0]!.shapes = [shape];
		Object.assign(shape.style, { bevel: { type: 5, width: 0.1, height: 0.1 } }, style);
		change?.(shape);
		const { svg, dispose } = renderPage(document, document.pages[0]!);
		dispose();
		return svg;
	};
	const turn = (z: number, perspective = 0) => ({
		x: 0,
		y: 0,
		z,
		perspective,
		keepTextFlat: false,
	});
	it('turns the light with a flat shape, and leaves it where it is for a turned solid', () => {
		/** The colors of the four sides of a box, 0.05 in inside, from the left clockwise. */
		const sides = (style: object, change?: (shape: VisioShape) => void) => {
			let box!: VisioShape;
			const svg = draw({ fill: '#808080', linePattern: 0, ...style }, (shape) => {
				Object.assign(shape, { width: 1, height: 1, transform: [1, 0, 0, 1, 0, 0] });
				shape.geometry = [{ path: 'M 0 0 L 1 0 L 1 1 L 0 1 Z', fill: true, stroke: false }];
				shape.text.plainText = '';
				change?.(shape);
				box = shape;
			});
			const root = svg.querySelector(':scope > g[transform]')!;
			const group = svg.querySelector(`[data-shape-id="${box.id}"]`)!;
			const [a, b, c, d, e, f] = box.transform;
			return [
				[0.05, 0.5],
				[0.5, 0.95],
				[0.95, 0.5],
				[0.5, 0.05],
			].map(([x, y]) =>
				Math.round(paintedAt(root, group, a * x! + c * y! + e, b * x! + d * y! + f)[0]),
			);
		};
		const upright = sides({});
		expect(new Set(upright).size).toBe(4);
		const quarter = (shape: VisioShape) => (shape.transform = [0, 1, -1, 0, 1, 0]);
		expect(sides({}, quarter)).toEqual(upright);
		// Turned in the plane of the picture alone, all of it turns.
		const [left, top, right, bottom] = upright;
		expect(sides({ rotation3d: turn(Math.PI / 2) })).toEqual([top, right, bottom, left]);
		// The angle of a shape turned out of that plane does not take the light along.
		const solid = sides({ rotation3d: { ...turn(0), x: 0.01 } }, quarter);
		for (const [side, value] of [bottom, left, top, right].entries())
			expect(Math.abs(solid[side]! - value!)).toBeLessThan(6);
	});
	it('is as see-through as the fill', () => {
		const shown = (fillOpacity: number) => {
			const svg = draw({ fillOpacity, linePattern: 0 });
			const picture = svg.querySelector('[data-bevel] image')!.getAttribute('href')!;
			const { alpha } = decodePng(
				Uint8Array.from(atob(picture.split(',')[1]!), (c) => c.charCodeAt(0)),
			)!;
			return alpha!.reduce((most, value) => Math.max(most, value), 0) / 255;
		};
		expect(shown(0.5)).toBeCloseTo(0.5, 1);
		expect(shown(1)).toBeCloseTo(1, 1);
	});
	it('marks only what a PDF simplifies', () => {
		const group = (perspective: number, letters = 1) =>
			draw({ bevel: undefined }, (shape) => {
				shape.text.plainText = 'ab '.repeat(letters);
				shape.text.runs = [];
				const child = structuredClone(shape);
				child.id = 'member';
				shape.kind = 'group';
				shape.children = [child];
				shape.style.rotation3d = { ...turn(0, perspective), x: 0.5 };
			}).querySelectorAll('[data-shape-id="member"] [data-solid3d]').length;
		expect(group(0)).toBe(0);
		expect(group(1)).toBe(0);
		// Too much to be shown in many triangles.
		expect(group(1, 4000)).toBe(1);
	});
});
