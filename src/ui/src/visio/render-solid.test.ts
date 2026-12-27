import { afterEach, expect, it } from 'vitest';
import { setupFormattingViewer as setup } from './__fixtures__/formatting-viewer';
import { renderPage } from './render-svg';
import { shadeColor } from 'ooxml-core/visio';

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
	expect(turned.hasAttribute('data-solid3d')).toBe(true);
	// Perspective cannot be a matrix: the outline is a projected polyline in the shape's own group.
	expect(turned.hasAttribute('transform')).toBe(false);
	const outline = turned.querySelector('[data-geometry]')!;
	expect(outline.getAttribute('d')).toMatch(/^M [-\d. ]+ L /);
	expect(turned.querySelector('[data-solid] > [data-contour]')).not.toBeNull();
	expect(turned.querySelector('[data-solid] > [data-extrusion]')).not.toBeNull();
	expect(turned.querySelector('[data-extrusion]')!.getAttribute('pointer-events')).toBe('none');
	const fills = [...turned.querySelectorAll('[data-extrusion] path')].map((p) =>
		p.getAttribute('fill'),
	);
	// Turned about the upright axis only, the box shows one side: the top recedes behind the front.
	expect(fills).toHaveLength(1);
	expect(fills.every((fill) => /^#[0-9a-f]{6}$/.test(fill!))).toBe(true);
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

it('leaves out a depth of more paths than a page has room for, and draws the rest', async () => {
	const ui = await setup();
	const document = ui.controller.state.document!;
	const [page] = document.pages;
	const [shape] = page!.shapes;
	const boxes = (count: number) =>
		Array.from({ length: count }, (_, i) => `M ${i} 0 L ${i} 1 L ${i + 0.5} 1 L ${i + 0.5} 0 Z`);
	const solid = (id: string, count: number) => ({
		...shape!,
		id,
		geometry: [{ path: boxes(count).join(' '), fill: true, stroke: true }],
		style: {
			...shape!.style,
			bevel: { type: 1, width: 0.1, height: 0.1 },
			extrusion: { depth: 0.5, color: '#336699' },
			contour: { size: 0.05, color: '#663399' },
			rotation3d: { x: 0.5, y: 0.4, z: 0, perspective: 0, keepTextFlat: false },
		},
	});
	// Two sides of each box show, once for the depth and once for the contour.
	page!.shapes = [solid('few', 100), solid('many', 15_000), solid('last', 100)];
	const rendered = renderPage(document, page!);
	const depth = (id: string) =>
		rendered.svg.querySelectorAll(`[data-shape-id="${id}"] [data-solid] path`).length;
	expect(depth('few')).toBeGreaterThan(400);
	expect(depth('many')).toBe(0);
	expect(rendered.svg.querySelector('[data-shape-id="many"] [data-geometry]')).not.toBeNull();
	expect(depth('last')).toBe(depth('few'));
	expect(rendered.warnings).toContainEqual(expect.stringContaining('safe rendering node limit'));
	rendered.dispose();
	ui.dispose();
	ui.controller.destroy();
});
