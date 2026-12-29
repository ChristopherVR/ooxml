import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import { setupFormattingViewer as setup } from './__fixtures__/formatting-viewer';
import { loadSolidPainter } from './chart-painter';
import { renderPage } from './render-svg';
import { shadeColor, type VisioShape } from 'ooxml-core/visio';

beforeAll(loadSolidPainter);
afterEach(() => document.body.replaceChildren());

it('shades a colour below and above its own value', () => {
	expect(shadeColor('#ff8040', 0.5)).toBe('#804020');
	expect(shadeColor('#000000', 1.5)).toBe('#808080');
	expect(shadeColor('#336699', 1)).toBe('#336699');
});

it('projects perspective, draws the extrusion and contour, and keeps the outline hit-testable', async () => {
	const ui = await setup();
	ui.selection();
	ui.press('bevel-circle');
	await ui.done();
	ui.press('rotation-3d-perspective-left');
	await ui.done();
	ui.commands.run({
		type: 'shape-format',
		patch: {
			extrusionDepth: 20,
			extrusionColor: '#ff0000',
			contourSize: 4,
			contourColor: '#008000',
		},
	});
	await ui.done();
	expect(ui.shape().style.extrusion?.color).toBe('#ff0000');
	const document = ui.controller.state.document!;
	const rendered = renderPage(document, document.pages[0]!);
	const turned = rendered.svg.querySelector('[data-rotation3d]')!;
	// Perspective cannot be a matrix: the outline is a projected polyline in the shape's own group.
	expect(turned.hasAttribute('transform')).toBe(false);
	const outline = turned.querySelector('[data-geometry]')!;
	expect(outline.getAttribute('d')).toMatch(/^M [-\d. ]+ L /);
	expect(turned.querySelector('[data-solid] > [data-contour]')).not.toBeNull();
	expect(turned.querySelector('[data-solid] > [data-extrusion]')).not.toBeNull();
	expect(turned.querySelector('[data-extrusion]')!.getAttribute('pointer-events')).toBe('none');
	const [side, tube, ...more] = turned.querySelectorAll('[data-extrusion] path');
	// Turned about the upright axis only, the box shows one side: the top recedes behind the front.
	expect(more).toEqual([]);
	expect(side!.getAttribute('fill')).toMatch(/^(#[0-9a-f]{6}|url\(#visio-shade-\d+\))$/);
	// The contour runs along its edges.
	expect(tube!.getAttribute('fill')).toBe('none');
	expect(tube!.getAttribute('stroke')).toBe('#008000');
	// The layers sit under the shape's own paths.
	expect(
		turned.querySelector('[data-solid]')!.compareDocumentPosition(outline) &
			Node.DOCUMENT_POSITION_FOLLOWING,
	).toBeTruthy();
	rendered.dispose();
	ui.dispose();
	ui.controller.destroy();
});

it('draws a depth only on a shape with a top bevel', async () => {
	const ui = await setup();
	ui.selection();
	ui.press('rotation-3d-isometric-right-up');
	await ui.done();
	ui.commands.run({ type: 'shape-format', patch: { extrusionDepth: 20 } });
	await ui.done();
	const document = ui.controller.state.document!;
	const rendered = renderPage(document, document.pages[0]!);
	expect(rendered.svg.querySelector('[data-extrusion]')).toBeNull();
	// Still the cheap parallel matrix: no perspective and nothing extruded.
	expect(rendered.svg.querySelector('[data-rotation3d]')!.getAttribute('transform')).toMatch(
		/^matrix\(/,
	);
	rendered.dispose();
	ui.dispose();
	ui.controller.destroy();
});

describe('many solids on a page', () => {
	/** Draws shapes made of the first one of a drawing. */
	async function draw(shapes: (first: VisioShape) => VisioShape[]) {
		const ui = await setup();
		const document = ui.controller.state.document!;
		const [page] = document.pages;
		page!.shapes = shapes(page!.shapes[0]!);
		const { svg, warnings, dispose } = renderPage(document, page!);
		dispose();
		ui.dispose();
		ui.controller.destroy();
		const count = (id: string, selector: string) =>
			svg.querySelectorAll(`[data-shape-id="${id}"] ${selector}`).length;
		return { svg, warnings, count };
	}
	const box = (left: number, low = 0, size = 0.5) =>
		`M ${left} ${low} L ${left} ${low + size} L ${left + size} ${low + size} L ${left + size} ${low} Z`;
	const solid = (shape: VisioShape, id: string, path: string, contour = true): VisioShape => ({
		...shape,
		id,
		geometry: [{ path, fill: true, stroke: true }],
		style: {
			...shape.style,
			bevel: { type: 1, width: 0.1, height: 0.1 },
			extrusion: { depth: 0.5, color: '#336699' },
			...(contour && { contour: { size: 0.05, color: '#663399' } }),
			rotation3d: { x: 0.5, y: 0.4, z: 0, perspective: 0, keepTextFlat: false },
		},
	});
	const boxes = (count: number) => Array.from({ length: count }, (_, i) => box(i)).join(' ');
	const missing = expect.stringContaining('inner walls of holes');

	it('leaves out a depth of more paths than there is room for, and draws the rest', async () => {
		// Two sides of each box show, once for the depth and once for the contour.
		const { count, warnings } = await draw((shape) => [
			solid(shape, 'few', boxes(100)),
			solid(shape, 'many', boxes(15_000)),
			solid(shape, 'last', boxes(100)),
		]);
		const depth = '[data-solid] path';
		expect(count('few', depth)).toBeGreaterThan(400);
		expect(count('many', depth)).toBe(0);
		expect(count('many', '[data-geometry]')).toBeGreaterThan(0);
		expect(count('last', depth)).toBe(count('few', depth));
		expect(warnings).toContainEqual(expect.stringContaining('depth or contour of some 3-D shapes'));
	});
	it('draws every flat shape after solids that have used up their room', async () => {
		const { svg, warnings, count } = await draw((shape) => [
			solid(shape, 'near', boxes(12_400)),
			solid(shape, 'none', boxes(1000)),
			...Array.from({ length: 300 }, (_, i) => ({ ...shape, id: `flat${i}` })),
		]);
		expect(count('near', '[data-solid] path')).toBeGreaterThan(49_000);
		expect(count('none', '[data-solid] path')).toBe(0);
		expect(svg.querySelectorAll('[data-shape-id^="flat"] > [data-geometry]')).toHaveLength(300);
		expect(warnings).not.toContainEqual(expect.stringContaining('safe rendering node limit'));
	});
	it('says once that a hole may have no inner walls', async () => {
		const hole = `${box(0, 0, 4)} ${box(1, 1, 2)}`;
		const plain = await draw((shape) => [solid(shape, 'hole', hole, false)]);
		expect(plain.warnings).not.toContainEqual(missing);
		// More edges than are compared.
		const large = `${boxes(300)} ${hole}`;
		const { warnings } = await draw((shape) =>
			['a', 'b'].map((id) => solid(shape, id, large, false)),
		);
		expect(warnings.filter((text) => text.includes('inner walls of holes'))).toHaveLength(1);
	});
	it('gives sixty plates with nineteen holes all of their walls', async () => {
		// A plate and holes of 48 edges.
		const circle = (x: number, y: number) =>
			`M ${Array.from({ length: 48 }, (_, i) => {
				const angle = (i * Math.PI) / 24;
				return `${x + 0.3 * Math.cos(angle)} ${y + 0.3 * Math.sin(angle)}`;
			}).join(' L ')} Z`;
		const holes = Array.from({ length: 19 }, (_, i) => circle(1 + (i % 5), 1 + Math.floor(i / 5)));
		const path = [box(0, 0, 6), ...holes].join(' ');
		const { svg, warnings } = await draw((shape) =>
			Array.from({ length: 60 }, (_, i) => solid(shape, `p${i}`, path, false)),
		);
		// A hole without inner walls shows as many, on its other side.
		const walls = (id: string) =>
			svg.querySelector(`[data-shape-id="${id}"] [data-solid]`)!.innerHTML;
		expect(walls('p59') === walls('p0')).toBe(true);
		expect(warnings).not.toContainEqual(missing);
	});
});
