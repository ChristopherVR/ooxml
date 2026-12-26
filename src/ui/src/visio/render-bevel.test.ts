import { afterEach, describe, expect, it } from 'vitest';
import type { VisioShape } from 'ooxml-core/visio';
import { demoDocument } from 'ooxml-core/visio/ui';
import { setupFormattingViewer as setup } from './__fixtures__/formatting-viewer';
import { renderPage } from './render-svg';

afterEach(() => document.body.replaceChildren());

const table = (svg: Element) =>
	svg
		.querySelector('feComponentTransfer feFuncA')!
		.getAttribute('tableValues')!
		.split(' ')
		.map(Number);

it('lights a height field built from the bevel type, the lighting and the material', async () => {
	const ui = await setup();
	ui.selection();
	ui.press('bevel-angle');
	await ui.done();
	const document = ui.controller.state.document!;
	const angle = renderPage(document, document.pages[0]!);
	const filter = angle.svg.querySelector('filter')!;
	expect([...filter.children].map((node) => node.localName).slice(0, 3)).toEqual([
		'feGaussianBlur',
		'feComponentTransfer',
		'feDiffuseLighting',
	]);
	const heights = table(angle.svg);
	expect(heights).toHaveLength(128);
	expect(Math.max(...heights)).toBe(1);
	const light = filter.querySelector('feDistantLight')!;
	expect(Number.isFinite(Number(light.getAttribute('azimuth')))).toBe(true);
	// The group no longer fades the overlay: the filter's alphas carry the strength.
	expect(angle.svg.querySelector('[data-bevel]')!.hasAttribute('opacity')).toBe(false);
	expect(angle.svg.querySelector('[data-bevel]')!.getAttribute('data-bevel-type')).toBe('5');
	angle.dispose();

	ui.press('bevel-circle');
	await ui.done();
	const circle = renderPage(ui.controller.state.document!, ui.controller.state.document!.pages[0]!);
	expect(table(circle.svg)).not.toEqual(heights);
	circle.dispose();

	// A saved lighting type moves the light; the flat material draws no bevel at all.
	const shape = ui.controller.state.document!.pages[0]!.shapes[0]!;
	const first = filter.querySelector('feDistantLight')!.getAttribute('azimuth');
	shape.style.bevel = { ...shape.style.bevel!, lighting: 5 };
	const relit = renderPage(ui.controller.state.document!, ui.controller.state.document!.pages[0]!);
	expect(relit.svg.querySelector('feDistantLight')!.getAttribute('azimuth')).not.toBe(first);
	relit.dispose();
	shape.style.bevel = { ...shape.style.bevel!, material: 7 };
	const flat = renderPage(ui.controller.state.document!, ui.controller.state.document!.pages[0]!);
	expect(flat.svg.querySelector('[data-bevel]')).toBeNull();
	flat.dispose();
	shape.style.bevel = { ...shape.style.bevel!, material: 10 };
	const powder = renderPage(ui.controller.state.document!, ui.controller.state.document!.pages[0]!);
	expect(powder.svg.querySelector('filter feFlood')).not.toBeNull();
	powder.dispose();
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
	perspective.dispose();
	// The same text under the parallel isometric preset takes the parallel matrix instead.
	ui.press('rotation-3d-isometric-right-up');
	await ui.done();
	const parallel = renderPage(
		ui.controller.state.document!,
		ui.controller.state.document!.pages[0]!,
	);
	expect(parallel.svg.querySelector('[data-rotation3d]')!.getAttribute('transform')).toMatch(
		/^matrix\(/,
	);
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
	const extrusion = { depth: 0.1, color: '#808080' };
	const azimuth = (svg: Element) =>
		Number(svg.querySelector('feDistantLight')!.getAttribute('azimuth'));

	it('turns the light with a solid as with a shape without depth', () => {
		const rotation3d = turn(Math.PI / 2);
		const plain = azimuth(draw({ rotation3d }));
		expect(azimuth(draw({ rotation3d, extrusion }))).toBeCloseTo(plain, 6);
		expect(azimuth(draw({}))).not.toBeCloseTo(plain, 0);
	});
	it('is as see-through as the fill', () => {
		const bevel = (svg: Element) => svg.querySelector('[data-bevel]')!;
		expect(bevel(draw({ fillOpacity: 0.5 })).getAttribute('opacity')).toBe('0.5');
		expect(bevel(draw({ fillOpacity: 1 })).hasAttribute('opacity')).toBe(false);
	});
	it('marks only what a PDF simplifies', () => {
		const group = (perspective: number) =>
			draw({ bevel: undefined }, (shape) => {
				const child = structuredClone(shape);
				child.id = 'member';
				shape.kind = 'group';
				shape.children = [child];
				shape.style.rotation3d = { ...turn(0, perspective), x: 0.5 };
			}).querySelectorAll('[data-shape-id="member"] [data-solid3d]').length;
		expect(group(0)).toBe(0);
		expect(group(1)).toBe(1);
	});
});
